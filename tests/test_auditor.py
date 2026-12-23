"""Bağımlılık grafiği, yapısal denetçi ve risk motoru birim testleri."""

from __future__ import annotations

from pathlib import Path

import pytest

from tablo_otopsi.auditor import (
    audit_workbook,
    build_dependency_graph,
    compute_topological_order,
    detect_cycles,
)
from tablo_otopsi.loader import load_xlsx
from tablo_otopsi.models import (
    Cell,
    CellDataType,
    DefinedName,
    ExternalLink,
    FindingCategory,
    FindingSeverity,
    Sheet,
    SheetVisibility,
    Workbook,
    column_letter_to_index,
)
from tests.fixtures_xlsx import (
    CellSpec,
    DefinedNameSpec,
    ExternalLinkSpec,
    SheetSpec,
    build_xlsx,
    create_sample_pricing_xlsx,
)


def _cell(
    sheet: str,
    ref: str,
    row: int,
    col_letter: str,
    value: object = None,
    formula: str | None = None,
    data_type: CellDataType = CellDataType.NUMBER,
    is_hidden: bool = False,
) -> Cell:
    return Cell(
        sheet=sheet,
        ref=ref,
        row=row,
        col=column_letter_to_index(col_letter),
        col_letter=col_letter,
        value=value,
        formula=formula,
        data_type=data_type,
        is_hidden=is_hidden,
    )


def _make_workbook(
    sheets: list[Sheet],
    external_links: list[ExternalLink] | None = None,
    defined_names: list[DefinedName] | None = None,
) -> Workbook:
    return Workbook(
        path="test.xlsx",
        sheets=sheets,
        external_links=external_links or [],
        defined_names=defined_names or [],
    )


def test_cross_sheet_and_range_dependency_graph_topological_order() -> None:
    veri = Sheet(
        name="Veri",
        index=0,
        cells={
            "A1": _cell("Veri", "A1", 1, "A", 10),
            "A2": _cell("Veri", "A2", 2, "A", 20),
            "A3": _cell("Veri", "A3", 3, "A", 30),
        },
    )
    ozet = Sheet(
        name="Ozet Rapor",
        index=1,
        cells={
            "B1": _cell("Ozet Rapor", "B1", 1, "B", 60, formula="SUM(Veri!A1:A3)"),
            "B2": _cell("Ozet Rapor", "B2", 2, "B", 72, formula="B1*1.2"),
            "C1": _cell("Ozet Rapor", "C1", 1, "C", 10, formula="Veri!A1"),
        },
    )
    wb = _make_workbook([veri, ozet])
    graph = build_dependency_graph(wb)

    assert graph.is_dag is True
    assert graph.cycles == []
    assert graph.cross_sheet_edge_count == 4
    assert graph.dependencies["'Ozet Rapor'!B1"] == {"Veri!A1", "Veri!A2", "Veri!A3"}
    assert graph.dependencies["'Ozet Rapor'!B2"] == {"'Ozet Rapor'!B1"}

    order = graph.topological_order
    assert order.index("Veri!A1") < order.index("'Ozet Rapor'!B1")
    assert order.index("Veri!A2") < order.index("'Ozet Rapor'!B1")
    assert order.index("Veri!A3") < order.index("'Ozet Rapor'!B1")
    assert order.index("'Ozet Rapor'!B1") < order.index("'Ozet Rapor'!B2")

    radius, deps = graph.get_blast_radius("Veri!A1")
    assert radius == 3
    assert deps == ["'Ozet Rapor'!B1", "'Ozet Rapor'!B2", "'Ozet Rapor'!C1"]


def test_axis_range_and_defined_name_dependencies() -> None:
    param = Sheet(
        name="Param",
        index=0,
        cells={"B1": _cell("Param", "B1", 1, "B", 0.2)},
    )
    satis = Sheet(
        name="Satis",
        index=1,
        cells={
            "A1": _cell("Satis", "A1", 1, "A", 100),
            "A2": _cell("Satis", "A2", 2, "A", 200),
            "B1": _cell("Satis", "B1", 1, "B", 300, formula="SUM(A:A)"),
            "C1": _cell("Satis", "C1", 1, "C", 60, formula="B1*KDV"),
        },
    )
    wb = _make_workbook(
        [param, satis],
        defined_names=[DefinedName(name="KDV", formula="Param!$B$1")],
    )
    graph = build_dependency_graph(wb)

    assert {"Satis!A1", "Satis!A2"}.issubset(graph.dependencies["Satis!B1"])
    assert graph.dependencies["Satis!C1"] == {"Satis!B1", "Param!B1"}
    radius, _ = graph.get_blast_radius("Param!B1")
    assert radius == 1


def test_circular_reference_detection_and_reporting() -> None:
    sheet = Sheet(
        name="Dongu",
        index=0,
        cells={
            "A1": _cell("Dongu", "A1", 1, "A", 1, formula="B1+1"),
            "B1": _cell("Dongu", "B1", 1, "B", 2, formula="A1+1"),
            "C1": _cell("Dongu", "C1", 1, "C", 3, formula="C1*2"),
            "D1": _cell("Dongu", "D1", 1, "D", 10),
        },
    )
    wb = _make_workbook([sheet])
    report = audit_workbook(wb)

    assert len(report.cycles) == 2
    assert ["Dongu!C1", "Dongu!C1"] in report.cycles
    assert ["Dongu!A1", "Dongu!B1", "Dongu!A1"] in report.cycles

    cycle_findings = [
        f for f in report.findings if f.category == FindingCategory.CIRCULAR_REFERENCE
    ]
    assert len(cycle_findings) == 2
    assert all(f.severity == FindingSeverity.CRITICAL for f in cycle_findings)
    assert report.dependency_stats["is_dag"] is False

    top_refs = {entry.cell_ref for entry in report.do_not_touch[:3]}
    assert top_refs == {"A1", "B1", "C1"}


def test_detect_cycles_and_topological_order_helpers() -> None:
    deps = {
        "A": {"B"},
        "B": {"C"},
        "C": {"A"},
        "D": {"E"},
        "E": set(),
    }
    cycles = detect_cycles(deps)
    assert cycles == [["A", "B", "C", "A"]]

    topo, remaining = compute_topological_order(deps)
    assert topo == ["E", "D"]
    assert remaining == ["A", "B", "C"]


def test_hidden_col_row_sheet_and_visible_formula_reference() -> None:
    gizli_sayfa = Sheet(
        name="GizliKur",
        index=0,
        visibility=SheetVisibility.HIDDEN,
        cells={"A1": _cell("GizliKur", "A1", 1, "A", 35.0)},
    )
    ana = Sheet(
        name="Ana",
        index=1,
        hidden_cols={"C"},
        hidden_rows={4},
        cells={
            "A1": _cell("Ana", "A1", 1, "A", 100),
            "C1": _cell("Ana", "C1", 1, "C", 0.1, is_hidden=True),
            "A4": _cell("Ana", "A4", 4, "A", 50, is_hidden=True),
            "D1": _cell("Ana", "D1", 1, "D", 10, formula="A1*C1"),
            "D2": _cell("Ana", "D2", 2, "D", 50, formula="SUM(A1:A4)"),
            "D3": _cell("Ana", "D3", 3, "D", 3500, formula="A1*GizliKur!A1"),
        },
    )
    wb = _make_workbook([gizli_sayfa, ana])
    report = audit_workbook(wb)

    high_hidden = [
        f
        for f in report.findings
        if f.severity == FindingSeverity.HIGH
        and f.category
        in {
            FindingCategory.HIDDEN_COLUMN,
            FindingCategory.HIDDEN_ROW,
            FindingCategory.HIDDEN_SHEET,
        }
    ]
    flagged = {(f.sheet, f.cell_ref, f.category) for f in high_hidden}
    assert ("Ana", "D1", FindingCategory.HIDDEN_COLUMN) in flagged
    assert ("Ana", "D2", FindingCategory.HIDDEN_ROW) in flagged
    assert ("Ana", "D3", FindingCategory.HIDDEN_SHEET) in flagged

    # Görünür formül tarafından kullanılan gizli hücreler risk listesinde yer almalı.
    dnt_map = {(e.sheet, e.cell_ref): e for e in report.do_not_touch}
    assert "hidden_dependency" in dnt_map[("Ana", "D1")].reasons
    assert "hidden_source_referenced" in dnt_map[("Ana", "C1")].reasons
    assert "hidden_source_referenced" in dnt_map[("Ana", "A4")].reasons
    assert "hidden_source_referenced" in dnt_map[("GizliKur", "A1")].reasons


def test_external_links_from_ooxml_and_formula_ast() -> None:
    sheet = Sheet(
        name="Sayfa1",
        index=0,
        cells={
            "A1": _cell("Sayfa1", "A1", 1, "A", 10, formula="[1]Kurlar!B2*2"),
            "A2": _cell("Sayfa1", "A2", 2, "A", 20, formula="[2]DisVeri!C5"),
        },
    )
    wb = _make_workbook(
        [sheet],
        external_links=[ExternalLink(index=1, target="kurlar_2026.xlsx", relation_id="rId9")],
        defined_names=[DefinedName(name="DIS_ORAN", formula="[1]Oranlar!A1")],
    )
    report = audit_workbook(wb)

    ext_findings = [f for f in report.findings if f.category == FindingCategory.EXTERNAL_LINK]
    sources = {f.details["source"] for f in ext_findings}
    assert sources == {"ooxml_relationship", "formula_ast", "defined_name"}

    a1_finding = next(f for f in ext_findings if f.cell_ref == "A1")
    assert a1_finding.details["external_references"][0]["resolved_target"] == "kurlar_2026.xlsx"
    assert report.summary["external_links_count"] == 2

    dnt_map = {(e.sheet, e.cell_ref): e for e in report.do_not_touch}
    assert "external_link" in dnt_map[("Sayfa1", "A1")].reasons
    assert "external_link" in dnt_map[("Sayfa1", "A2")].reasons


def test_manual_override_formula_deviation_and_magic_numbers() -> None:
    cells: dict[str, Cell] = {
        "A1": _cell("Satis", "A1", 1, "A", "Adet", data_type=CellDataType.STRING),
        "B1": _cell("Satis", "B1", 1, "B", "Fiyat", data_type=CellDataType.STRING),
        "C1": _cell("Satis", "C1", 1, "C", "Tutar", data_type=CellDataType.STRING),
    }
    for row in range(2, 7):
        cells[f"A{row}"] = _cell("Satis", f"A{row}", row, "A", row)
        cells[f"B{row}"] = _cell("Satis", f"B{row}", row, "B", 100)

    cells["C2"] = _cell("Satis", "C2", 2, "C", 200, formula="A2*B2*1.18")
    cells["C3"] = _cell("Satis", "C3", 3, "C", 300, formula="A3*B3*1.18")
    cells["C4"] = _cell("Satis", "C4", 4, "C", 400, formula="A4*B4*1.18")
    cells["C5"] = _cell("Satis", "C5", 5, "C", 550, formula="A5*B5*1.20")
    cells["C6"] = _cell("Satis", "C6", 6, "C", 999)

    wb = _make_workbook([Sheet(name="Satis", index=0, cells=cells)])
    report = audit_workbook(wb)

    overrides = [f for f in report.findings if f.category == FindingCategory.MANUAL_OVERRIDE]
    deviations = [f for f in report.findings if f.category == FindingCategory.FORMULA_DEVIATION]
    magics = [f for f in report.findings if f.category == FindingCategory.MAGIC_NUMBER]

    assert [(f.sheet, f.cell_ref) for f in overrides] == [("Satis", "C6")]
    assert overrides[0].severity == FindingSeverity.HIGH
    assert [(f.sheet, f.cell_ref) for f in deviations] == [("Satis", "C5")]
    assert deviations[0].severity == FindingSeverity.HIGH
    assert len(magics) == 4
    c2_magic = next(f for f in magics if f.cell_ref == "C2")
    assert 1.18 in c2_magic.details["numbers"]


def test_column_without_dominant_formula_skips_override_findings() -> None:
    cells = {
        "A1": _cell("S", "A1", 1, "A", "Baslik", data_type=CellDataType.STRING),
        "A2": _cell("S", "A2", 2, "A", 10, formula="B2*2"),
        "A3": _cell("S", "A3", 3, "A", 20, formula="B3+5"),
        "A4": _cell("S", "A4", 4, "A", 30, formula="B4*3"),
        "A5": _cell("S", "A5", 5, "A", 40),
    }
    wb = _make_workbook([Sheet(name="S", index=0, cells=cells)])
    report = audit_workbook(wb)

    assert not any(f.category == FindingCategory.MANUAL_OVERRIDE for f in report.findings)
    assert not any(f.category == FindingCategory.FORMULA_DEVIATION for f in report.findings)


def test_conditional_depth_thresholds_and_volatile_functions() -> None:
    sheet = Sheet(
        name="Kurallar",
        index=0,
        cells={
            "A1": _cell("Kurallar", "A1", 1, "A", 150),
            "B1": _cell(
                "Kurallar",
                "B1",
                1,
                "B",
                0.2,
                formula="IF(A1>=200,0.3,IF(A1>=100,0.2,IF(A1>=50,0.1,0)))",
            ),
            "C1": _cell("Kurallar", "C1", 1, "C", 1, formula="ROUND(A1*1.18,2)"),
            "D1": _cell("Kurallar", "D1", 1, "D", 1, formula="TODAY()+30"),
        },
    )
    report = audit_workbook(_make_workbook([sheet]))

    complex_f = [f for f in report.findings if f.category == FindingCategory.COMPLEX_CONDITION]
    assert len(complex_f) == 1
    assert complex_f[0].cell_ref == "B1"
    assert complex_f[0].severity == FindingSeverity.HIGH
    assert complex_f[0].details["max_depth"] == 3

    thresh_f = [f for f in report.findings if f.category == FindingCategory.HARDCODED_THRESHOLD]
    assert len(thresh_f) == 1
    values = [t["value"] for t in thresh_f[0].details["thresholds"]]
    assert values == [200, 100, 50]

    # ROUND'un ikinci argümanı (2) sihirli sayı olarak raporlanmamalı.
    c1_magic = next(
        f
        for f in report.findings
        if f.category == FindingCategory.MAGIC_NUMBER and f.cell_ref == "C1"
    )
    assert c1_magic.details["numbers"] == [1.18]

    volatile_f = [f for f in report.findings if f.category == FindingCategory.VOLATILE_FUNCTION]
    assert [(f.cell_ref, f.details["functions"]) for f in volatile_f] == [("D1", ["TODAY"])]


def test_do_not_touch_deterministic_and_bounded_scores() -> None:
    sheet = Sheet(
        name="Risk",
        index=0,
        hidden_cols={"A"},
        cells={
            "A1": _cell("Risk", "A1", 1, "A", 10, is_hidden=True),
            "B1": _cell("Risk", "B1", 1, "B", 20, formula="IF(A1>5,IF(A1>8,[1]Dis!A1,1),0)"),
            "C1": _cell("Risk", "C1", 1, "C", 30, formula="B1*2"),
            "D1": _cell("Risk", "D1", 1, "D", 40, formula="C1+5"),
            "E1": _cell("Risk", "E1", 1, "E", 50, formula="D1+B1"),
        },
    )
    wb = _make_workbook([sheet], external_links=[ExternalLink(index=1, target="dis.xlsx")])

    first = audit_workbook(wb)
    second = audit_workbook(wb)
    assert first.to_dict() == second.to_dict()

    for entry in first.do_not_touch:
        assert 0 <= entry.risk_score <= 100

    top = first.do_not_touch[0]
    assert top.cell_ref == "B1"
    assert top.blast_radius == 3
    assert "hidden_dependency" in top.reasons
    assert "external_link" in top.reasons
    assert "conditional_depth:2" in top.reasons
    assert top.risk_score > first.do_not_touch[-1].risk_score


def test_end_to_end_with_sample_pricing_xlsx(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyatlandirma.xlsx")
    wb = load_xlsx(xlsx_path)
    report = audit_workbook(wb)

    assert report.summary["hidden_sheets"] == 1
    assert report.summary["hidden_cols_count"] == 1
    assert report.summary["hidden_rows_count"] == 1
    assert report.summary["external_links_count"] == 1
    assert report.summary["manual_override_count"] == 2
    assert report.summary["cycle_count"] == 0

    override_refs = {
        f.cell_ref for f in report.findings if f.category == FindingCategory.MANUAL_OVERRIDE
    }
    assert override_refs == {"E4", "E5"}

    ext_sources = {
        f.details["source"]
        for f in report.findings
        if f.category == FindingCategory.EXTERNAL_LINK
    }
    assert ext_sources == {"ooxml_relationship", "formula_ast"}

    # Tüm bulgu kimlikleri sıralı ve benzersiz olmalı.
    ids = [f.id for f in report.findings]
    assert ids == [f"F{i:03d}" for i in range(1, len(ids) + 1)]


def test_invalid_ratio_parameters_raise_value_error() -> None:
    wb = _make_workbook([])
    with pytest.raises(ValueError):
        audit_workbook(wb, dominant_ratio=0.0)
    with pytest.raises(ValueError):
        audit_workbook(wb, min_formula_ratio=1.5)


def test_summary_formula_in_column_has_medium_severity(tmp_path: Path) -> None:
    xlsx_path = build_xlsx(
        output_path=tmp_path / "ozet.xlsx",
        sheets=[
            SheetSpec(
                name="Satis",
                cells=[
                    CellSpec("A1", "Urun"),
                    CellSpec("B1", "Adet"),
                    CellSpec("C1", "Fiyat"),
                    CellSpec("D1", "Tutar"),
                    CellSpec("B2", 1),
                    CellSpec("C2", 10),
                    CellSpec("D2", 10, formula="B2*C2"),
                    CellSpec("B3", 2),
                    CellSpec("C3", 10),
                    CellSpec("D3", 20, formula="B3*C3"),
                    CellSpec("B4", 3),
                    CellSpec("C4", 10),
                    CellSpec("D4", 30, formula="B4*C4"),
                    CellSpec("D5", 60, formula="SUM(D2:D4)"),
                ],
            )
        ],
        external_links=[ExternalLinkSpec(target="ekstra.xlsx", index=1)],
        defined_names=[DefinedNameSpec(name="SABIT", formula="10")],
    )
    wb = load_xlsx(xlsx_path)
    report = audit_workbook(wb)

    deviations = [f for f in report.findings if f.category == FindingCategory.FORMULA_DEVIATION]
    assert len(deviations) == 1
    assert deviations[0].cell_ref == "D5"
    assert deviations[0].severity == FindingSeverity.MEDIUM
    assert deviations[0].details["is_summary_formula"] is True
