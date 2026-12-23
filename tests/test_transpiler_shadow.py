"""Python mantık üreticisi ve paralel gölge çalıştırıcı birim testleri."""

from __future__ import annotations

import ast
from pathlib import Path
from typing import Any

import pytest

from tablo_otopsi.auditor import audit_workbook
from tablo_otopsi.loader import load_xlsx
from tablo_otopsi.models import (
    Cell,
    CellDataType,
    DefinedName,
    DiffReason,
    ExternalLink,
    Sheet,
    Workbook,
    column_letter_to_index,
)
from tablo_otopsi.shadow import ShadowExecutionError, run_shadow_diff
from tablo_otopsi.transpiler import (
    TranspilationError,
    analyze_sheet_logic,
    sanitize_identifier,
    transpile_sheet_logic,
)
from tests.fixtures_xlsx import (
    CellSpec,
    ExternalLinkSpec,
    SheetSpec,
    build_xlsx,
    create_sample_pricing_xlsx,
)


def _exec_generated(code: str) -> dict[str, Any]:
    ast.parse(code)
    namespace: dict[str, Any] = {}
    exec(compile(code, "<test_generated_logic>", "exec"), namespace)
    return namespace


def _cell(
    sheet: str,
    ref: str,
    row: int,
    col_letter: str,
    value: object = None,
    formula: str | None = None,
    data_type: CellDataType | None = None,
) -> Cell:
    if data_type is None:
        if value is None:
            data_type = CellDataType.EMPTY
        elif isinstance(value, bool):
            data_type = CellDataType.BOOLEAN
        elif isinstance(value, int | float):
            data_type = CellDataType.NUMBER
        else:
            data_type = CellDataType.STRING
    return Cell(
        sheet=sheet,
        ref=ref,
        row=row,
        col=column_letter_to_index(col_letter),
        col_letter=col_letter,
        value=value,
        formula=formula,
        data_type=data_type,
    )


def test_sanitize_identifier_turkish_and_keywords() -> None:
    assert sanitize_identifier("Ürün Adı", "col_a") == "urun_adi"
    assert sanitize_identifier("BirimFiyat", "col_d") == "birim_fiyat"
    assert sanitize_identifier("ÜrünAdı", "col_a") == "urun_adi"
    assert sanitize_identifier("KDVOrani", "col_f") == "kdv_orani"
    assert sanitize_identifier("İskonto Oranı (%)", "col_e") == "iskonto_orani"
    assert sanitize_identifier("1. Çeyrek", "col_b") == "col_1_ceyrek"
    assert sanitize_identifier("class", "col_c") == "class_col"
    assert sanitize_identifier("!!!", "col_d") == "col_d"


def test_transpile_sample_pricing_sheet_and_execute(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat.xlsx")
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)

    code = transpile_sheet_logic(wb, audit, "Fiyatlandirma")
    tree = ast.parse(code)
    assert any(
        isinstance(node, ast.FunctionDef) and node.name == "calculate_row"
        for node in tree.body
    )
    assert "tablo_otopsi" not in code

    ns = _exec_generated(code)
    calc_row = ns["calculate_row"]

    # Başlık adlarıyla çağrı
    r1 = calc_row({"Urun": "Koli A", "Adet": 5, "BirimMaliyet": 40, "BirimFiyat": 100})
    assert r1["IskontoOrani"] == 0
    assert r1["NetTutar"] == 500

    # Eşik üstü adet -> %15 iskonto
    r2 = calc_row({"Urun": "Koli B", "Adet": 12, "BirimMaliyet": 38, "BirimFiyat": 100})
    assert r2["IskontoOrani"] == 0.15
    assert r2["NetTutar"] == pytest.approx(1020.0)

    # Sütun harfleri ve sadeleştirilmiş alan adlarıyla çağrı
    r3 = calc_row({"B": 10, "D": 200})
    assert r3["IskontoOrani"] == 0.15
    assert r3["NetTutar"] == pytest.approx(1700.0)

    r4 = calc_row({"adet": 4, "birim_fiyat": 50})
    assert r4["IskontoOrani"] == 0
    assert r4["NetTutar"] == 200


def test_shadow_diff_detects_manual_overrides_on_sample_xlsx(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat_shadow.xlsx")
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)

    report = run_shadow_diff(wb, audit, "Fiyatlandirma", tolerance=1e-6)

    assert report.total_checked == 8
    assert report.matched_count == 4
    assert report.mismatch_count == 4
    assert report.match_rate == pytest.approx(0.5)
    assert report.reason_counts == {DiffReason.MANUAL_OVERRIDE.value: 4}

    diff_map = {d.cell_ref: d for d in report.diffs}
    assert set(diff_map.keys()) == {"E4", "F4", "E5", "F5"}

    assert diff_map["E4"].reason == DiffReason.MANUAL_OVERRIDE
    assert diff_map["E4"].expected == pytest.approx(0.25)
    assert diff_map["E4"].actual == pytest.approx(0.15)
    assert diff_map["E4"].column == "E"
    assert diff_map["E4"].row == 4

    assert diff_map["F4"].reason == DiffReason.MANUAL_OVERRIDE
    assert diff_map["F4"].expected == pytest.approx(1350.0)
    assert diff_map["F4"].actual == pytest.approx(1530.0)
    assert "E4" in diff_map["F4"].explanation

    assert diff_map["E5"].reason == DiffReason.MANUAL_OVERRIDE
    assert diff_map["E5"].expected == pytest.approx(0.2)
    assert diff_map["E5"].actual == pytest.approx(0.15)


def test_shadow_diff_with_history_csv(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat_csv.xlsx")
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)

    csv_path = tmp_path / "gecmis_satislar.csv"
    csv_path.write_text(
        "\n".join(
            [
                "Urun,Adet,BirimMaliyet,BirimFiyat,IskontoOrani,NetTutar",
                "Satir1,5,40,100,0,500",
                "Satir2,10,40,100,0.15,850",
                "Istisna,20,40,100,0.25,1500",
            ]
        ),
        encoding="utf-8",
    )

    report = run_shadow_diff(
        wb,
        audit,
        "Fiyatlandirma",
        history_csv=csv_path,
        tolerance=1e-6,
    )

    csv_diffs = [d for d in report.diffs if d.sheet == "gecmis_satislar.csv"]
    assert len(csv_diffs) == 2
    assert {d.cell_ref for d in csv_diffs} == {"E4", "F4"}
    assert all(d.reason == DiffReason.MANUAL_OVERRIDE for d in csv_diffs)
    assert report.total_checked == 14
    assert report.matched_count == 8
    assert report.mismatch_count == 6


def test_shadow_diff_formula_deviation_stale_cache_drift_and_error(tmp_path: Path) -> None:
    xlsx_path = build_xlsx(
        output_path=tmp_path / "nedenler.xlsx",
        sheets=[
            SheetSpec(
                name="Analiz",
                cells=[
                    CellSpec("A1", "Adet"),
                    CellSpec("B1", "Fiyat"),
                    CellSpec("C1", "Tutar"),
                    # Normal eşleşen satırlar
                    CellSpec("A2", 10),
                    CellSpec("B2", 100),
                    CellSpec("C2", 1000, formula="A2*B2"),
                    CellSpec("A3", 20),
                    CellSpec("B3", 50),
                    CellSpec("C3", 1000, formula="A3*B3"),
                    # Formül sapması (baskın A*B yerine A*B+50)
                    CellSpec("A4", 5),
                    CellSpec("B4", 100),
                    CellSpec("C4", 550, formula="A4*B4+50"),
                    # Bayat önbellek (formül doğru, cached değer eski)
                    CellSpec("A5", 4),
                    CellSpec("B5", 100),
                    CellSpec("C5", 390, formula="A5*B5"),
                    # Kayan nokta/yuvarlama sapması (tolerans üstü, drift_tolerance altı)
                    CellSpec("A6", 1),
                    CellSpec("B6", 100),
                    CellSpec("C6", 100.0005, formula="A6*B6"),
                ],
            )
        ],
    )
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)

    report = run_shadow_diff(
        wb,
        audit,
        "Analiz",
        tolerance=1e-6,
        drift_tolerance=1e-3,
    )
    by_ref = {d.cell_ref: d for d in report.diffs}

    assert by_ref["C4"].reason == DiffReason.FORMULA_DEVIATION
    assert by_ref["C5"].reason == DiffReason.CACHED_VALUE_STALE
    assert by_ref["C5"].expected == 390
    assert by_ref["C5"].actual == 400
    # C6'da cached=100.0005 ve evaluated=100 olduğundan bayat önbellek de yakalanır;
    # aynı zamanda küçük kayan nokta sapmasını ayrı senaryoda doğruluyoruz.
    assert by_ref["C6"].reason == DiffReason.CACHED_VALUE_STALE

    # Kayan nokta sapması: özel üretilen kodun 1e-5 sapması -> FLOATING_POINT_DRIFT
    plan = analyze_sheet_logic(wb, audit, "Analiz")
    drifted_code = plan.source_code.replace(
        "    return result\n",
        '    result["Tutar"] = result["Tutar"] + 1e-5\n    return result\n',
        1,
    )
    drift_report = run_shadow_diff(
        wb,
        audit,
        "Analiz",
        generated_code=drifted_code,
        tolerance=1e-6,
        drift_tolerance=1e-3,
    )
    c2_drift = next(d for d in drift_report.diffs if d.cell_ref == "C2")
    assert c2_drift.reason == DiffReason.FLOATING_POINT_DRIFT
    assert c2_drift.delta == pytest.approx(1e-5)

    # Tolerans genişletildiğinde C2 eşleşmeli
    relaxed = run_shadow_diff(
        wb,
        audit,
        "Analiz",
        generated_code=drifted_code,
        tolerance=1e-4,
    )
    assert all(d.cell_ref != "C2" for d in relaxed.diffs)


def test_shadow_diff_external_link_missing(tmp_path: Path) -> None:
    xlsx_path = build_xlsx(
        output_path=tmp_path / "dis_baglanti.xlsx",
        sheets=[
            SheetSpec(
                name="Kur",
                cells=[
                    CellSpec("A1", "Kod"),
                    CellSpec("B1", "Oran"),
                    CellSpec("A2", "USD"),
                    CellSpec("B2", 34.5, formula="[1]Kurlar!B2"),
                    CellSpec("A3", "EUR"),
                    CellSpec("B3", 37.2, formula="[1]Kurlar!B3"),
                ],
            )
        ],
        external_links=[ExternalLinkSpec(target="kurlar.xlsx", index=1)],
    )
    wb = load_xlsx(xlsx_path)
    audit = audit_workbook(wb)

    report = run_shadow_diff(wb, audit, "Kur")
    assert report.mismatch_count == 2
    assert report.reason_counts == {DiffReason.EXTERNAL_LINK_MISSING.value: 2}
    assert all(d.actual == "#REF!" for d in report.diffs)


def test_transpiler_supports_lookup_round_iferror_defined_names_and_topological_order() -> None:
    param = Sheet(
        name="Param",
        index=0,
        cells={
            "A1": _cell("Param", "A1", 1, "A", "A"),
            "B1": _cell("Param", "B1", 1, "B", 10),
            "A2": _cell("Param", "A2", 2, "A", "B"),
            "B2": _cell("Param", "B2", 2, "B", 20),
        },
    )
    veri = Sheet(
        name="Hesap",
        index=1,
        cells={
            "A1": _cell("Hesap", "A1", 1, "A", "Kod"),
            "B1": _cell("Hesap", "B1", 1, "B", "Bolen"),
            "C1": _cell("Hesap", "C1", 1, "C", "Toplam"),
            "D1": _cell("Hesap", "D1", 1, "D", "Katsayi"),
            "A2": _cell("Hesap", "A2", 2, "A", "A"),
            "B2": _cell("Hesap", "B2", 2, "B", 2),
            # C2, D2'den sonra değil önce yer almasına rağmen D2'ye bağlı!
            "C2": _cell("Hesap", "C2", 2, "C", 6.0, formula="ROUND(IFERROR(D2/B2,0)*(1+KDV),2)"),
            "D2": _cell("Hesap", "D2", 2, "D", 10, formula="VLOOKUP(A2,Param!$A$1:$B$2,2,FALSE)"),
            "A3": _cell("Hesap", "A3", 3, "A", "B"),
            "B3": _cell("Hesap", "B3", 3, "B", 0),
            "C3": _cell("Hesap", "C3", 3, "C", 0.0, formula="ROUND(IFERROR(D3/B3,0)*(1+KDV),2)"),
            "D3": _cell("Hesap", "D3", 3, "D", 20, formula="VLOOKUP(A3,Param!$A$1:$B$2,2,FALSE)"),
        },
    )
    wb = Workbook(
        path="complex.xlsx",
        sheets=[param, veri],
        defined_names=[DefinedName(name="KDV", formula="0.2")],
        external_links=[ExternalLink(index=1, target="dummy.xlsx")],
    )
    plan = analyze_sheet_logic(wb, None, "Hesap")
    assert plan.calculated_columns == ["D", "C"]

    ns = _exec_generated(plan.source_code)
    calc_row = ns["calculate_row"]
    assert calc_row({"Kod": "A", "Bolen": 2})["Toplam"] == 6.0
    assert calc_row({"Kod": "B", "Bolen": 0})["Toplam"] == 0
    assert calc_row({"Kod": "B", "Bolen": 3})["Toplam"] == 8.0


def test_transpiler_and_shadow_error_cases() -> None:
    empty_sheet = Sheet(name="Bos", index=0)
    wb = Workbook(path="empty.xlsx", sheets=[empty_sheet])

    with pytest.raises(TranspilationError):
        transpile_sheet_logic(wb, None, "OlmayanSayfa")

    code = transpile_sheet_logic(wb, None, "Bos")
    ns = _exec_generated(code)
    assert ns["calculate_row"]({"x": 1}) == {"x": 1}

    report = run_shadow_diff(wb, None, "Bos")
    assert report.total_checked == 0
    assert report.mismatch_count == 0
    assert report.match_rate == 1.0

    with pytest.raises(ShadowExecutionError):
        run_shadow_diff(wb, None, "Bos", generated_code="def bozuk(:\n")

    with pytest.raises(ValueError):
        run_shadow_diff(wb, None, "Bos", tolerance=-1.0)


def test_shadow_diff_evaluation_error_mismatch_code() -> None:
    sheet = Sheet(
        name="Hata",
        index=0,
        cells={
            "A1": _cell("Hata", "A1", 1, "A", "Pay"),
            "B1": _cell("Hata", "B1", 1, "B", "Payda"),
            "C1": _cell("Hata", "C1", 1, "C", "Oran"),
            "A2": _cell("Hata", "A2", 2, "A", 10),
            "B2": _cell("Hata", "B2", 2, "B", 2),
            "C2": _cell("Hata", "C2", 2, "C", 5.0, formula="A2/B2"),
            "A3": _cell("Hata", "A3", 3, "A", 10),
            "B3": _cell("Hata", "B3", 3, "B", 0),
            "C3": _cell(
                "Hata",
                "C3",
                3,
                "C",
                "#DIV/0!",
                formula="A3/B3",
                data_type=CellDataType.ERROR,
            ),
        },
    )
    wb = Workbook(path="err.xlsx", sheets=[sheet])
    report = run_shadow_diff(wb, None, "Hata")
    assert report.total_checked == 2
    assert report.matched_count == 2
    assert report.mismatch_count == 0

    broken_code = (
        "def calculate_row(row):\n"
        "    raise ZeroDivisionError('patladi')\n"
    )
    err_report = run_shadow_diff(wb, None, "Hata", generated_code=broken_code)
    assert err_report.mismatch_count == 2
    assert err_report.reason_counts == {DiffReason.ERROR_MISMATCH.value: 2}
