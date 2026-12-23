"""Davranış spesifikasyonu, JSON risk raporları ve uç durum pytest üreticisi."""

from __future__ import annotations

import json
import math
from collections.abc import Callable, Mapping
from pathlib import Path
from typing import Any

from tablo_otopsi.evaluator import is_error_code
from tablo_otopsi.formula_parser import (
    BinaryOpNode,
    CellRefNode,
    FormulaNode,
    FormulaParseError,
    FuncCallNode,
    UnaryOpNode,
    extract_conditional_chains,
    parse_formula,
)
from tablo_otopsi.models import (
    AuditFinding,
    AuditReport,
    AutopsyBundle,
    CellDataType,
    DiffReason,
    FindingCategory,
    ShadowReport,
    Sheet,
    Workbook,
)
from tablo_otopsi.transpiler import TranspilationResult, analyze_sheet_logic, sanitize_identifier

_VISIBILITY_LABELS: dict[str, str] = {
    "visible": "Görünür",
    "hidden": "Gizli",
    "veryHidden": "Çok Gizli",
}


def _md_escape(value: Any) -> str:
    """Markdown tablo hücresi için güvenli tek satırlık metin üretir."""
    if value is None:
        return "-"
    text = str(value).replace("\r\n", " ").replace("\n", " ").replace("\r", " ")
    return text.replace("|", "\\|").strip() or "-"


def _format_value(value: Any) -> str:
    """Sayısal veya metinsel değeri Markdown çıktısı için biçimlendirir."""
    if value is None:
        return "-"
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, float):
        if math.isfinite(value):
            return f"{value:.6g}"
        return str(value)
    return str(value)


def _format_percent(rate: float) -> str:
    """0.0-1.0 aralığındaki oranı Türkçe yüzde metnine çevirir."""
    return f"%{rate * 100:.2f}"


def _write_json(path: Path, payload: Any) -> Path:
    """Belirtilen veriyi deterministik anahtar sıralamasıyla UTF-8 JSON olarak yazar."""
    path.parent.mkdir(parents=True, exist_ok=True)
    content = json.dumps(payload, ensure_ascii=False, indent=2, sort_keys=True) + "\n"
    path.write_text(content, encoding="utf-8")
    return path


def _load_generated_calculate_row(
    source_code: str,
) -> Callable[[Mapping[str, Any]], dict[str, Any]]:
    """Üretilen Python kaynak kodunu geçici ad alanında yükler ve calculate_row döndürür."""
    namespace: dict[str, Any] = {"__name__": "tablo_otopsi_generator_preview"}
    exec(compile(source_code, "<generated_logic>", "exec"), namespace)
    calc_fn = namespace.get("calculate_row")
    if not callable(calc_fn):
        raise ValueError("Üretilen kod içinde çağrılabilir 'calculate_row' bulunamadı.")
    return calc_fn


def _is_number(value: Any) -> bool:
    return isinstance(value, int | float) and not isinstance(value, bool)


def _values_equal(expected: Any, actual: Any, tolerance: float = 1e-6) -> bool:
    if is_error_code(expected) or is_error_code(actual):
        return is_error_code(expected) and is_error_code(actual) and str(expected) == str(actual)
    if isinstance(expected, bool) or isinstance(actual, bool):
        return isinstance(expected, bool) and isinstance(actual, bool) and expected is actual
    if _is_number(expected) and _is_number(actual):
        f_exp = float(expected)
        f_act = float(actual)
        if not (math.isfinite(f_exp) and math.isfinite(f_act)):
            return (math.isnan(f_exp) and math.isnan(f_act)) or f_exp == f_act
        return abs(f_act - f_exp) <= tolerance
    return expected == actual


def _ensure_transpilation(
    workbook: Workbook,
    audit: AuditReport,
    transpilation: TranspilationResult | None,
    sheet_name: str | None,
) -> TranspilationResult:
    if transpilation is not None:
        return transpilation
    return analyze_sheet_logic(workbook, audit, sheet_name)


def _collect_threshold_entries(
    plan: TranspilationResult,
) -> list[dict[str, Any]]:
    """Hesaplanan sütunların baskın AST'lerinden koşullu kural ve eşik özetlerini çıkarır."""
    entries: list[dict[str, Any]] = []
    for col_letter in plan.calculated_columns:
        meta = plan.columns[col_letter]
        if not meta.sample_formula:
            continue
        try:
            ast_node = parse_formula(meta.sample_formula)
        except FormulaParseError:
            continue
        chain = extract_conditional_chains(ast_node)
        if chain.branch_count == 0:
            continue
        entries.append(
            {
                "col_letter": col_letter,
                "header": meta.header,
                "formula": meta.sample_formula,
                "chain": chain,
            }
        )
    return entries


def _find_comparison_input_col(
    node: FormulaNode,
    plan: TranspilationResult,
    sample_row: int,
) -> str | None:
    """Koşul düğümündeki karşılaştırmanın başvurduğu aynı satır girdi sütununu bulur."""
    input_set = set(plan.input_columns)

    def _walk(curr: FormulaNode) -> str | None:
        if isinstance(curr, CellRefNode):
            if (
                curr.external_book is None
                and not curr.row_abs
                and curr.row == sample_row
                and curr.col.upper() in input_set
            ):
                return curr.col.upper()
            return None
        if isinstance(curr, BinaryOpNode):
            left_col = _walk(curr.left)
            if left_col is not None:
                return left_col
            return _walk(curr.right)
        if isinstance(curr, UnaryOpNode):
            return _walk(curr.operand)
        if isinstance(curr, FuncCallNode):
            for arg in curr.args:
                found = _walk(arg)
                if found is not None:
                    return found
        return None

    return _walk(node)


def _extract_numeric_boundary_targets(
    plan: TranspilationResult,
) -> list[dict[str, Any]]:
    """AST eşik değerlerinden benzersiz (girdi_sütunu, eşik, operatör) sınır hedefleri üretir."""
    targets: list[dict[str, Any]] = []
    seen: set[tuple[str, float, str, str]] = set()

    for col_letter in plan.calculated_columns:
        meta = plan.columns[col_letter]
        if not meta.sample_formula:
            continue
        try:
            ast_node = parse_formula(meta.sample_formula)
        except FormulaParseError:
            continue
        chain = extract_conditional_chains(ast_node)
        for branch in chain.branches:
            if not branch.thresholds:
                continue
            target_col = _find_comparison_input_col(branch.condition, plan, meta.sample_row)
            if target_col is None:
                continue
            target_header = plan.headers_by_col.get(target_col, target_col)
            for threshold in branch.thresholds:
                if threshold.kind != "number" or not _is_number(threshold.value):
                    continue
                val = threshold.value
                if not math.isfinite(float(val)):
                    continue
                key = (target_col, float(val), threshold.operator, col_letter)
                if key in seen:
                    continue
                seen.add(key)
                targets.append(
                    {
                        "calc_col": col_letter,
                        "calc_header": meta.header,
                        "input_col": target_col,
                        "input_header": target_header,
                        "operator": threshold.operator,
                        "value": val,
                        "expression": threshold.expression,
                    }
                )
    return targets


def _format_finding_rows(findings: list[AuditFinding]) -> list[str]:
    if not findings:
        return ["_Bu kategoride bulgu tespit edilmedi._"]
    lines = [
        "| Kimlik | Önem | Sayfa | Hücre | Açıklama |",
        "| --- | --- | --- | --- | --- |",
    ]
    for finding in findings:
        lines.append(
            f"| {_md_escape(finding.id)} | {_md_escape(finding.severity.value)} | "
            f"{_md_escape(finding.sheet)} | {_md_escape(finding.cell_ref)} | "
            f"{_md_escape(finding.message)} |"
        )
    return lines


def generate_behavior_spec(
    workbook: Workbook,
    audit: AuditReport,
    shadow: ShadowReport | None = None,
    transpilation: TranspilationResult | None = None,
    *,
    sheet_name: str | None = None,
) -> str:
    """Denetim ve gölge çalıştırma sonuçlarından Türkçe davranış spesifikasyonu üretir."""
    plan = _ensure_transpilation(workbook, audit, transpilation, sheet_name)

    hidden_findings = [
        f
        for f in audit.findings
        if f.category
        in {
            FindingCategory.HIDDEN_SHEET,
            FindingCategory.HIDDEN_COLUMN,
            FindingCategory.HIDDEN_ROW,
        }
    ]
    external_findings = [
        f for f in audit.findings if f.category == FindingCategory.EXTERNAL_LINK
    ]
    override_findings = [
        f
        for f in audit.findings
        if f.category in {FindingCategory.MANUAL_OVERRIDE, FindingCategory.FORMULA_DEVIATION}
    ]
    threshold_entries = _collect_threshold_entries(plan)

    lines: list[str] = [
        "# Tablo Otopsi — Davranış Spesifikasyonu",
        "",
        "## 1. Genel Özet",
        "",
        f"- **Kaynak Dosya:** `{workbook.path}`",
        f"- **Dosya Biçimi:** `{workbook.file_format}`",
        f"- **Toplam Sayfa / Hücre / Formül:** {len(workbook.sheets)} / "
        f"{workbook.total_cells} / {workbook.total_formulas}",
        f"- **Analiz Edilen Sayfa:** `{plan.sheet_name}`",
        f"- **Toplam Denetim Bulgusu:** {len(audit.findings)}",
        f"- **Döngüsel Başvuru Sayısı:** {len(audit.cycles)}",
    ]
    if shadow is not None:
        lines.append(
            f"- **Gölge Çalıştırma Eşleşme Oranı:** {_format_percent(shadow.match_rate)} "
            f"({shadow.matched_count}/{shadow.total_checked})"
        )
    else:
        lines.append("- **Gölge Çalıştırma Eşleşme Oranı:** Çalıştırılmadı")

    lines.extend(["", "## 2. Sayfa Şeması", ""])
    if workbook.sheets:
        lines.extend(
            [
                "| Sayfa | Görünürlük | Maks. Satır | Maks. Sütun | Hücre | Formül | "
                "Gizli Satırlar | Gizli Sütunlar |",
                "| --- | --- | ---: | ---: | ---: | ---: | --- | --- |",
            ]
        )
        for sheet in workbook.sheets:
            vis = _VISIBILITY_LABELS.get(sheet.visibility.value, sheet.visibility.value)
            hidden_rows = (
                ", ".join(str(r) for r in sorted(sheet.hidden_rows))
                if sheet.hidden_rows
                else "-"
            )
            hidden_cols = (
                ", ".join(sorted(sheet.hidden_cols)) if sheet.hidden_cols else "-"
            )
            formula_count = sum(1 for c in sheet.cells.values() if c.has_formula)
            lines.append(
                f"| {_md_escape(sheet.name)} | {vis} | {sheet.max_row} | {sheet.max_col} | "
                f"{len(sheet.cells)} | {formula_count} | {hidden_rows} | {hidden_cols} |"
            )
    else:
        lines.append("_Çalışma kitabında sayfa bulunamadı._")

    lines.extend(["", "## 3. Girdi ve Çıktı Sütunları", ""])
    if plan.input_columns or plan.calculated_columns:
        lines.extend(
            [
                "| Sütun | Başlık | Python Alanı | Rol | Baskın Formül | Bağımlılıklar |",
                "| --- | --- | --- | --- | --- | --- |",
            ]
        )
        for col_letter in plan.input_columns:
            header = plan.headers_by_col.get(col_letter, col_letter)
            field_name = plan.field_names_by_col.get(col_letter, col_letter.lower())
            lines.append(
                f"| {col_letter} | {_md_escape(header)} | `{field_name}` | Girdi | - | - |"
            )
        for col_letter in plan.calculated_columns:
            meta = plan.columns[col_letter]
            deps = ", ".join(meta.dependencies) if meta.dependencies else "-"
            formula_text = f"`={meta.sample_formula}`" if meta.sample_formula else "-"
            lines.append(
                f"| {col_letter} | {_md_escape(meta.header)} | `{meta.field_name}` | "
                f"Çıktı (Hesaplanan) | {_md_escape(formula_text)} | {deps} |"
            )
    else:
        lines.append("_Bu sayfada ayrıştırılabilir sütun şeması bulunamadı._")

    lines.extend(["", "## 4. Koşullu Karar Kuralları", ""])
    if threshold_entries:
        for entry in threshold_entries:
            chain = entry["chain"]
            lines.append(
                f"### {entry['col_letter']} — {_md_escape(entry['header'])}"
            )
            lines.append("")
            lines.append(f"- **Formül:** `={entry['formula']}`")
            lines.append(f"- **Fonksiyonlar:** {', '.join(chain.functions)}")
            lines.append(
                f"- **Maks. Derinlik / Dal Sayısı:** {chain.max_depth} / {chain.branch_count}"
            )
            if chain.conditions:
                lines.append(
                    "- **Koşul İfadeleri:** "
                    + ", ".join(f"`{cond}`" for cond in chain.conditions)
                )
            if chain.thresholds:
                lines.extend(
                    [
                        "",
                        "| İfade | Operatör | Eşik Değeri | Tür |",
                        "| --- | --- | --- | --- |",
                    ]
                )
                for th in chain.thresholds:
                    lines.append(
                        f"| `{_md_escape(th.expression)}` | `{th.operator}` | "
                        f"`{_format_value(th.value)}` | {th.kind} |"
                    )
            lines.append("")
    else:
        lines.append("_Baskın sütun formüllerinde koşullu karar dalı tespit edilmedi._")

    lines.extend(["", "## 5. Gizli Bağımlılıklar", ""])
    lines.extend(_format_finding_rows(hidden_findings))
    if workbook.defined_names:
        lines.extend(
            [
                "",
                "### Tanımlı Adlar",
                "",
                "| Ad | Kapsam | Formül | Gizli |",
                "| --- | --- | --- | --- |",
            ]
        )
        for dn in workbook.defined_names:
            scope = dn.scope or "Çalışma Kitabı"
            hidden_label = "Evet" if dn.hidden else "Hayır"
            lines.append(
                f"| `{_md_escape(dn.name)}` | {_md_escape(scope)} | "
                f"`{_md_escape(dn.formula)}` | {hidden_label} |"
            )

    lines.extend(["", "## 6. Dış Bağlantılar", ""])
    if workbook.external_links:
        lines.extend(
            [
                "| İndeks | Hedef Dosya | İlişki Kimliği | Açıklama |",
                "| ---: | --- | --- | --- |",
            ]
        )
        for link in workbook.external_links:
            lines.append(
                f"| {link.index} | `{_md_escape(link.target)}` | "
                f"{_md_escape(link.relation_id)} | {_md_escape(link.description)} |"
            )
        lines.append("")
    lines.extend(_format_finding_rows(external_findings))

    lines.extend(["", "## 7. Manuel İstisnalar ve Formül Sapmaları", ""])
    lines.extend(_format_finding_rows(override_findings))
    if audit.cycles:
        lines.extend(["", "### Döngüsel Referanslar", ""])
        for cycle in audit.cycles:
            lines.append(f"- {' -> '.join(cycle)}")

    lines.extend(["", "## 8. Gölge Çalıştırma (Shadow Replay) Özeti", ""])
    if shadow is None:
        lines.append("_Gölge çalıştırma raporu sağlanmadı._")
    else:
        lines.extend(
            [
                f"- **Toplam Kontrol Edilen Hücre:** {shadow.total_checked}",
                f"- **Eşleşen:** {shadow.matched_count}",
                f"- **Uyuşmayan:** {shadow.mismatch_count}",
                f"- **Eşleşme Oranı:** {_format_percent(shadow.match_rate)}",
            ]
        )
        if shadow.reason_counts:
            lines.extend(
                [
                    "",
                    "| Kök Neden | Adet |",
                    "| --- | ---: |",
                ]
            )
            for reason, count in sorted(shadow.reason_counts.items()):
                lines.append(f"| `{reason}` | {count} |")
        if shadow.diffs:
            lines.extend(
                [
                    "",
                    "| Sayfa | Hücre | Beklenen | Üretilen | Neden | Açıklama |",
                    "| --- | --- | --- | --- | --- | --- |",
                ]
            )
            for diff in shadow.diffs[:25]:
                lines.append(
                    f"| {_md_escape(diff.sheet)} | {_md_escape(diff.cell_ref)} | "
                    f"`{_format_value(diff.expected)}` | `{_format_value(diff.actual)}` | "
                    f"`{diff.reason.value}` | {_md_escape(diff.explanation)} |"
                )

    lines.extend(["", "## 9. Bu Hücreye Dokunma Listesi", ""])
    if audit.do_not_touch:
        lines.extend(
            [
                "| Sayfa | Hücre | Risk Puanı | Etki Yarıçapı | Nedenler | Formül |",
                "| --- | --- | ---: | ---: | --- | --- |",
            ]
        )
        for entry in audit.do_not_touch:
            reasons = "; ".join(entry.reasons) if entry.reasons else "-"
            formula_str = f"`={entry.formula}`" if entry.formula else "-"
            lines.append(
                f"| {_md_escape(entry.sheet)} | {_md_escape(entry.cell_ref)} | "
                f"{entry.risk_score} | {entry.blast_radius} | "
                f"{_md_escape(reasons)} | {_md_escape(formula_str)} |"
            )
    else:
        lines.append("_Yüksek riskli hücre tespit edilmedi._")

    lines.append("")
    return "\n".join(lines)


def _infer_baseline_row(
    sheet: Sheet,
    plan: TranspilationResult,
    override_rows: set[int],
) -> dict[str, Any]:
    """Sınır ve uç durum testleri için örnek girdi satırı oluşturur."""
    for row_num in range(plan.data_start_row, plan.data_end_row + 1):
        if row_num in override_rows:
            continue
        candidate: dict[str, Any] = {}
        has_any = False
        for col_letter in plan.input_columns:
            header = plan.headers_by_col.get(col_letter, col_letter)
            cell = sheet.cells.get(f"{col_letter}{row_num}")
            val = cell.value if cell is not None else None
            if val is not None:
                has_any = True
            candidate[header] = val
        if has_any:
            return candidate

    fallback: dict[str, Any] = {}
    for col_letter in plan.input_columns:
        header = plan.headers_by_col.get(col_letter, col_letter)
        fallback[header] = 100
    return fallback


def _is_numeric_column(sheet: Sheet, plan: TranspilationResult, col_letter: str) -> bool:
    for row_num in range(plan.data_start_row, plan.data_end_row + 1):
        cell = sheet.cells.get(f"{col_letter}{row_num}")
        if cell is None or cell.is_empty:
            continue
        if cell.data_type == CellDataType.NUMBER or _is_number(cell.value):
            return True
    return False


def _format_expected_assertion(var_expr: str, expected: Any) -> str:
    if isinstance(expected, float) and math.isfinite(expected):
        return f"assert {var_expr} == pytest.approx({expected!r}, abs=1e-6)"
    if isinstance(expected, bool) or expected is None or isinstance(expected, int | str):
        return f"assert {var_expr} == {expected!r}"
    return f"assert {var_expr} == {str(expected)!r}"


def _format_boundary_value(threshold: int | float, offset: int) -> int | float:
    if isinstance(threshold, int) and not isinstance(threshold, bool):
        return threshold + offset
    return round(float(threshold) + offset, 6)


def generate_edge_case_tests(
    workbook: Workbook,
    audit: AuditReport,
    shadow: ShadowReport | None = None,
    transpilation: TranspilationResult | None = None,
    *,
    sheet_name: str | None = None,
    module_name: str = "generated_logic",
) -> str:
    """Üretilen mantık modülü için geçmiş, eşik sınır ve uç durum pytest paketi üretir."""
    plan = _ensure_transpilation(workbook, audit, transpilation, sheet_name)
    sheet = workbook.get_sheet(plan.sheet_name)

    lines: list[str] = [
        f'"""Tablo Otopsi: {plan.sheet_name!r} için otomatik üretilen pytest paketi."""',
        "",
        "from __future__ import annotations",
        "",
        "import importlib.util",
        "from pathlib import Path",
        "from typing import Any",
        "",
        "import pytest",
        "",
        f'_MODULE_PATH = Path(__file__).with_name("{module_name}.py")',
        f'_SPEC = importlib.util.spec_from_file_location("{module_name}", _MODULE_PATH)',
        "assert _SPEC is not None and _SPEC.loader is not None",
        "_LOGIC_MODULE = importlib.util.module_from_spec(_SPEC)",
        "_SPEC.loader.exec_module(_LOGIC_MODULE)",
        "calculate_row = _LOGIC_MODULE.calculate_row",
        "",
    ]

    if sheet is None or not plan.calculated_columns:
        lines.extend(
            [
                "",
                "def test_passthrough_empty_schema() -> None:",
                '    """Hesaplanan sütun olmayan sayfada satırın korunduğunu doğrular."""',
                '    sample = {"ornek": 1}',
                "    result = calculate_row(sample)",
                '    assert result == {"ornek": 1}',
                "",
            ]
        )
        return "\n".join(lines)

    calc_fn = _load_generated_calculate_row(plan.source_code)
    calc_headers = [plan.headers_by_col[c] for c in plan.calculated_columns]
    ext_col_set = set(plan.external_columns)

    override_refs: set[str] = set()
    deviation_refs: set[str] = set()
    for finding in audit.findings:
        if finding.sheet != plan.sheet_name:
            continue
        if finding.category == FindingCategory.MANUAL_OVERRIDE:
            override_refs.add(finding.cell_ref)
        elif finding.category == FindingCategory.FORMULA_DEVIATION:
            deviation_refs.add(finding.cell_ref)

    shadow_diff_by_ref: dict[str, Any] = {}
    if shadow is not None:
        for diff in shadow.diffs:
            if diff.sheet == plan.sheet_name:
                shadow_diff_by_ref[diff.cell_ref] = diff

    override_rows: set[int] = set()
    historical_cases: list[tuple[int, dict[str, Any], dict[str, Any]]] = []
    override_cases: list[tuple[int, str, str, dict[str, Any], Any, Any, str]] = []

    for row_num in range(plan.data_start_row, plan.data_end_row + 1):
        row_input: dict[str, Any] = {}
        has_any_cell = False
        for col_letter in plan.input_columns:
            header = plan.headers_by_col.get(col_letter, col_letter)
            cell = sheet.cells.get(f"{col_letter}{row_num}")
            val = cell.value if cell is not None else None
            row_input[header] = val
            if cell is not None and not cell.is_empty:
                has_any_cell = True

        for col_letter in plan.calculated_columns:
            cell = sheet.cells.get(f"{col_letter}{row_num}")
            if cell is not None and not cell.is_empty:
                has_any_cell = True

        if not has_any_cell:
            continue

        actual_row = calc_fn(row_input)
        clean_expected: dict[str, Any] = {}
        row_has_exception = False

        for col_letter in plan.calculated_columns:
            if col_letter in ext_col_set:
                continue
            ref = f"{col_letter}{row_num}"
            header = plan.headers_by_col[col_letter]
            cell = sheet.cells.get(ref)
            cached = cell.value if cell is not None else None
            actual = actual_row.get(header)
            diff = shadow_diff_by_ref.get(ref)

            is_manual = ref in override_refs or (
                diff is not None and diff.reason == DiffReason.MANUAL_OVERRIDE
            )
            is_deviation = ref in deviation_refs or (
                diff is not None and diff.reason == DiffReason.FORMULA_DEVIATION
            )
            if is_manual or is_deviation:
                row_has_exception = True
                override_rows.add(row_num)
                if diff is not None:
                    reason_label = diff.reason.value
                    expected_val = diff.expected
                else:
                    reason_label = (
                        DiffReason.MANUAL_OVERRIDE.value
                        if is_manual
                        else DiffReason.FORMULA_DEVIATION.value
                    )
                    expected_val = cached
                override_cases.append(
                    (row_num, ref, header, dict(row_input), expected_val, actual, reason_label)
                )
            elif cached is not None and _values_equal(cached, actual):
                clean_expected[header] = cached

        if not row_has_exception and clean_expected:
            historical_cases.append((row_num, dict(row_input), clean_expected))

    # 1. Geçmiş satır doğrulama testleri
    if historical_cases:
        for row_num, row_input, expected_map in historical_cases:
            lines.extend(
                [
                    "",
                    f"def test_historical_row_{row_num}() -> None:",
                    f'    """{plan.sheet_name!r} sayfası {row_num}. satır doğrulaması."""',
                    f"    row_input = {row_input!r}",
                    "    result = calculate_row(row_input)",
                ]
            )
            for header, exp_val in expected_map.items():
                lines.append(f"    {_format_expected_assertion(f'result[{header!r}]', exp_val)}")
            lines.append("")

    # 2. AST eşik değerleri için sınır testleri (eşik-1, eşik, eşik+1)
    baseline_row = _infer_baseline_row(sheet, plan, override_rows)
    boundary_targets = _extract_numeric_boundary_targets(plan)
    if boundary_targets:
        for idx, target in enumerate(boundary_targets, start=1):
            input_header = target["input_header"]
            calc_header = target["calc_header"]
            threshold = target["value"]
            expr_text = target["expression"]
            safe_col = sanitize_identifier(input_header, fallback=target["input_col"].lower())
            safe_calc = sanitize_identifier(calc_header, fallback=target["calc_col"].lower())

            val_below = _format_boundary_value(threshold, -1)
            val_at = threshold
            val_above = _format_boundary_value(threshold, 1)

            cases: list[tuple[str, int | float, Any]] = []
            for label, test_val in (
                ("esik_eksi_1", val_below),
                ("esik", val_at),
                ("esik_arti_1", val_above),
            ):
                probe = dict(baseline_row)
                probe[input_header] = test_val
                out = calc_fn(probe).get(calc_header)
                cases.append((label, test_val, out))

            lines.extend(
                [
                    "",
                    "@pytest.mark.parametrize(",
                    '    ("label", "value", "expected"),',
                    "    [",
                ]
            )
            for label, test_val, out in cases:
                lines.append(f"        ({label!r}, {test_val!r}, {out!r}),")
            lines.extend(
                [
                    "    ],",
                    ")",
                    f"def test_threshold_boundary_{idx}_{safe_col}_{safe_calc}(",
                    "    label: str,",
                    "    value: int | float,",
                    "    expected: Any,",
                    ") -> None:",
                    f'    """Eşik sınır testi ({expr_text}): eşik-1, eşik ve eşik+1."""',
                    f"    row_input = {baseline_row!r}",
                    f"    row_input[{input_header!r}] = value",
                    "    result = calculate_row(row_input)",
                    f"    actual = result[{calc_header!r}]",
                    "    if isinstance(expected, float):",
                    "        assert actual == pytest.approx(expected, abs=1e-6), label",
                    "    else:",
                    "        assert actual == expected, label",
                    "",
                ]
            )

    # 3. Sıfır, negatif ve boş girdi kontrolleri
    zero_row: dict[str, Any] = {}
    negative_row: dict[str, Any] = {}
    empty_row: dict[str, Any] = {}
    for col_letter in plan.input_columns:
        header = plan.headers_by_col.get(col_letter, col_letter)
        if _is_number(baseline_row.get(header)) or _is_numeric_column(sheet, plan, col_letter):
            zero_row[header] = 0
            negative_row[header] = -10
        else:
            zero_row[header] = 0
            negative_row[header] = -1
        empty_row[header] = None

    lines.extend(
        [
            "",
            "def test_edge_case_zero_inputs() -> None:",
            '    """Sıfır girdi değerleriyle çökme olmadan çıktı üretildiğini doğrular."""',
            f"    result = calculate_row({zero_row!r})",
            "    assert isinstance(result, dict)",
            f"    for col in {calc_headers!r}:",
            "        assert col in result",
            "",
            "",
            "def test_edge_case_negative_inputs() -> None:",
            '    """Negatif girdi değerleriyle çökme olmadan çıktı üretildiğini doğrular."""',
            f"    result = calculate_row({negative_row!r})",
            "    assert isinstance(result, dict)",
            f"    for col in {calc_headers!r}:",
            "        assert col in result",
            "",
            "",
            "def test_edge_case_empty_inputs() -> None:",
            '    """Boş (None) ve eksik girdi sözlüğüyle güvenli çalışmayı doğrular."""',
            f"    result_none = calculate_row({empty_row!r})",
            "    assert isinstance(result_none, dict)",
            "    result_empty = calculate_row({})",
            "    assert isinstance(result_empty, dict)",
            f"    for col in {calc_headers!r}:",
            "        assert col in result_none",
            "        assert col in result_empty",
            "",
        ]
    )

    # 4. Manuel istisna satırlarına ait belgelenmiş testler
    if override_cases:
        for _row_num, ref, header, row_input, manual_val, rule_val, reason in override_cases:
            safe_ref = ref.lower()
            lines.extend(
                [
                    "",
                    f"def test_manual_override_{safe_ref}() -> None:",
                    f'    """Belgelenmiş istisna ({ref}, {reason}):',
                    "",
                    f"    Tablo değeri ({manual_val!r}) yerine baskın kural sonucu "
                    f"({rule_val!r}) doğrulanır.",
                    '    """',
                    f"    row_input = {row_input!r}",
                    "    result = calculate_row(row_input)",
                    f"    {_format_expected_assertion(f'result[{header!r}]', rule_val)}",
                ]
            )
            if not _values_equal(manual_val, rule_val):
                lines.append(f"    assert result[{header!r}] != {manual_val!r}")
            lines.append("")

    return "\n".join(lines)


def export_autopsy_package(
    output_dir: str | Path,
    workbook: Workbook,
    audit: AuditReport,
    shadow: ShadowReport | None = None,
    *,
    generated_code: str | None = None,
    transpilation: TranspilationResult | None = None,
    sheet_name: str | None = None,
    write_logic: bool = True,
) -> AutopsyBundle:
    """Tüm rapor, spesifikasyon, Python mantık kodu ve test paketini dizine yazar."""
    out_dir = Path(output_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    plan = _ensure_transpilation(workbook, audit, transpilation, sheet_name)
    effective_shadow = (
        shadow if shadow is not None else ShadowReport(source_path=workbook.path)
    )

    _write_json(out_dir / "audit_report.json", audit.to_dict())
    _write_json(
        out_dir / "do_not_touch.json",
        {
            "count": len(audit.do_not_touch),
            "entries": [entry.to_dict() for entry in audit.do_not_touch],
            "source_path": audit.source_path,
        },
    )
    _write_json(out_dir / "shadow_diff.json", effective_shadow.to_dict())

    spec_path = out_dir / "behavior_spec.md"
    spec_content = generate_behavior_spec(
        workbook,
        audit,
        effective_shadow,
        plan,
        sheet_name=sheet_name,
    )
    spec_path.write_text(spec_content, encoding="utf-8")

    logic_path_str: str | None = None
    if write_logic or generated_code is not None:
        logic_path = out_dir / "generated_logic.py"
        logic_source = generated_code if generated_code is not None else plan.source_code
        logic_path.write_text(logic_source, encoding="utf-8")
        logic_path_str = str(logic_path)

    tests_path = out_dir / "test_generated_logic.py"
    tests_source = generate_edge_case_tests(
        workbook,
        audit,
        effective_shadow,
        plan,
        sheet_name=sheet_name,
        module_name="generated_logic",
    )
    tests_path.write_text(tests_source, encoding="utf-8")

    return AutopsyBundle(
        workbook=workbook,
        audit_report=audit,
        shadow_report=effective_shadow,
        generated_logic_path=logic_path_str,
        generated_tests_path=str(tests_path),
        behavior_spec_path=str(spec_path),
    )


__all__ = [
    "export_autopsy_package",
    "generate_behavior_spec",
    "generate_edge_case_tests",
]
