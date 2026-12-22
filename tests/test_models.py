"""Çekirdek veri modelleri ve .xlsx fixture üreticisi birim testleri."""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

from tablo_otopsi import __version__
from tablo_otopsi.models import (
    AuditFinding,
    AuditReport,
    AutopsyBundle,
    Cell,
    CellDataType,
    DefinedName,
    DiffReason,
    DiffRecord,
    DoNotTouchEntry,
    ExternalLink,
    FindingCategory,
    FindingSeverity,
    ShadowReport,
    Sheet,
    SheetVisibility,
    Workbook,
    column_letter_to_index,
    index_to_column_letter,
    make_cell_address,
    parse_cell_ref,
)
from tests.fixtures_xlsx import (
    CellSpec,
    DefinedNameSpec,
    ExternalLinkSpec,
    SheetSpec,
    build_xlsx,
    create_sample_pricing_xlsx,
)


def test_version_defined() -> None:
    assert __version__ == "0.1.0"


@pytest.mark.parametrize(
    ("letter", "index"),
    [("A", 1), ("Z", 26), ("AA", 27), ("AZ", 52), ("BA", 53)],
)
def test_column_index_roundtrip(letter: str, index: int) -> None:
    assert column_letter_to_index(letter) == index
    assert column_letter_to_index(letter.lower()) == index
    assert index_to_column_letter(index) == letter


def test_invalid_column_and_ref_helpers() -> None:
    with pytest.raises(ValueError):
        column_letter_to_index("1A")
    with pytest.raises(ValueError):
        index_to_column_letter(0)
    with pytest.raises(ValueError):
        parse_cell_ref("INVALID")
    with pytest.raises(ValueError):
        parse_cell_ref("A0")


def test_parse_and_make_cell_address() -> None:
    assert parse_cell_ref("$b$12") == ("B", 12)
    assert make_cell_address("Satis", "c3") == "Satis!C3"
    assert make_cell_address("Aylik Rapor", "$D$4") == "'Aylik Rapor'!D4"


def test_workbook_sheet_and_cell_models() -> None:
    cell_a1 = Cell(
        sheet="Satis",
        ref="A1",
        row=1,
        col=1,
        col_letter="A",
        value=100,
        data_type=CellDataType.NUMBER,
    )
    cell_b1 = Cell(
        sheet="Satis",
        ref="B1",
        row=1,
        col=2,
        col_letter="B",
        value=120,
        formula="A1*1.2",
        data_type=CellDataType.NUMBER,
    )
    cell_empty = Cell(sheet="Satis", ref="C1", row=1, col=3, col_letter="C")
    cell_err = Cell(
        sheet="Satis",
        ref="D1",
        row=1,
        col=4,
        col_letter="D",
        value="#DIV/0!",
        data_type=CellDataType.ERROR,
    )

    assert cell_b1.address == "Satis!B1"
    assert cell_b1.has_formula is True
    assert cell_a1.has_formula is False
    assert cell_empty.is_empty is True
    assert cell_err.is_error is True

    sheet = Sheet(
        name="Satis",
        index=0,
        visibility=SheetVisibility.HIDDEN,
        cells={"A1": cell_a1, "B1": cell_b1, "C1": cell_empty, "D1": cell_err},
        hidden_rows={4},
        hidden_cols={"C"},
        max_row=4,
        max_col=4,
    )
    assert sheet.is_hidden is True
    assert sheet.get_cell("$b$1") is cell_b1
    assert sheet.row_values(1) == {"A": 100, "B": 120, "C": None, "D": "#DIV/0!"}
    assert [c.ref for c in sheet.formula_cells()] == ["B1"]

    wb = Workbook(
        path="ornek.xlsx",
        sheets=[sheet],
        defined_names=[DefinedName(name="KDV", formula="0.2")],
        external_links=[ExternalLink(index=1, target="kurlar.xlsx")],
    )
    assert wb.sheet_names == ["Satis"]
    assert wb.total_cells == 4
    assert wb.total_formulas == 1
    assert wb.get_cell("Satis", "A1") is cell_a1
    assert wb.get_cell("Yok", "A1") is None

    wb_dict = wb.to_dict()
    assert wb_dict["total_formulas"] == 1
    assert wb_dict["sheets"][0]["visibility"] == "hidden"


def test_audit_shadow_and_bundle_models() -> None:
    finding = AuditFinding(
        id="F001",
        category=FindingCategory.MANUAL_OVERRIDE,
        severity=FindingSeverity.HIGH,
        sheet="Satis",
        cell_ref="E5",
        message="Baskın formül örüntüsünden sapma tespit edildi.",
    )
    low_entry = DoNotTouchEntry(sheet="Satis", cell_ref="A1", risk_score=-10)
    high_entry = DoNotTouchEntry(
        sheet="Satis",
        cell_ref="E5",
        risk_score=140,
        reasons=["manual_override"],
        blast_radius=5,
        dependents=["Satis!F5"],
        formula="0.2",
    )
    assert low_entry.risk_score == 0
    assert high_entry.risk_score == 100

    audit = AuditReport(
        source_path="ornek.xlsx",
        findings=[finding],
        do_not_touch=[high_entry],
        cycles=[["Satis!A1", "Satis!B1", "Satis!A1"]],
    )
    audit_dict = audit.to_dict()
    assert audit_dict["findings"][0]["category"] == "manual_override"
    assert audit_dict["do_not_touch"][0]["risk_score"] == 100

    empty_shadow = ShadowReport(source_path="ornek.xlsx")
    assert empty_shadow.match_rate == 1.0

    diff = DiffRecord(
        sheet="Satis",
        row=5,
        column="E",
        cell_ref="E5",
        expected=0.15,
        actual=0.2,
        reason=DiffReason.MANUAL_OVERRIDE,
        explanation="Elle yazılmış iskonto oranı.",
        delta=0.05,
    )
    shadow = ShadowReport(
        source_path="ornek.xlsx",
        total_checked=10,
        matched_count=9,
        mismatch_count=1,
        diffs=[diff],
        reason_counts={"MANUAL_OVERRIDE": 1},
    )
    assert shadow.match_rate == pytest.approx(0.9)
    assert shadow.to_dict()["diffs"][0]["reason"] == "MANUAL_OVERRIDE"

    wb = Workbook(path="ornek.xlsx")
    bundle = AutopsyBundle(workbook=wb, audit_report=audit, shadow_report=shadow)
    bundle_dict = bundle.to_dict()
    assert bundle_dict["shadow_report"]["mismatch_count"] == 1
    assert bundle_dict["generated_logic_path"] is None


def test_build_xlsx_creates_valid_ooxml(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "fixture.xlsx"
    result = build_xlsx(
        output_path=xlsx_path,
        sheets=[
            SheetSpec(
                name="Veri",
                hidden_cols={"B"},
                hidden_rows={3},
                cells=[
                    CellSpec("A1", "Tutar"),
                    CellSpec("B1", "Maliyet"),
                    CellSpec("A2", 100),
                    CellSpec("B2", 60),
                    CellSpec(
                        "C2",
                        40,
                        formula="A2-B2",
                        shared_group="0",
                        shared_ref="C2:C3",
                        is_shared_master=True,
                    ),
                    CellSpec("A3", 200),
                    CellSpec("B3", 120),
                    CellSpec("C3", 80, formula="", shared_group="0"),
                ],
            )
        ],
        external_links=[ExternalLinkSpec(target="dis_veri.xlsx", index=1)],
        defined_names=[DefinedNameSpec(name="MARJ", formula="0.25", local_sheet_id=0)],
    )

    assert result == xlsx_path
    assert xlsx_path.exists()

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        names = set(zf.namelist())
        expected_parts = {
            "[Content_Types].xml",
            "_rels/.rels",
            "xl/workbook.xml",
            "xl/_rels/workbook.xml.rels",
            "xl/styles.xml",
            "xl/sharedStrings.xml",
            "xl/worksheets/sheet1.xml",
            "xl/externalLinks/externalLink1.xml",
            "xl/externalLinks/_rels/externalLink1.xml.rels",
        }
        assert expected_parts.issubset(names)

        # Her XML dosyasının iyi biçimli (well-formed) olduğunu doğrula.
        for name in names:
            if name.endswith((".xml", ".rels")):
                ET.fromstring(zf.read(name))

        sheet_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert 'hidden="1"' in sheet_xml
        assert "A2-B2" in sheet_xml
        assert "<v>40</v>" in sheet_xml

        ext_rels = zf.read("xl/externalLinks/_rels/externalLink1.xml.rels").decode("utf-8")
        assert 'Target="dis_veri.xlsx"' in ext_rels


def test_build_xlsx_requires_at_least_one_sheet(tmp_path: Path) -> None:
    with pytest.raises(ValueError):
        build_xlsx(tmp_path / "empty.xlsx", sheets=[])


def test_create_sample_pricing_xlsx(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyatlandirma.xlsx")
    assert xlsx_path.exists()

    with zipfile.ZipFile(xlsx_path, "r") as zf:
        wb_xml = zf.read("xl/workbook.xml").decode("utf-8")
        assert "Fiyatlandirma" in wb_xml
        assert 'state="hidden"' in wb_xml
        assert "KDV_ORANI" in wb_xml
        sheet1_xml = zf.read("xl/worksheets/sheet1.xml").decode("utf-8")
        assert "IF(B2&gt;=10,0.15,0)" in sheet1_xml
        assert 'hidden="1"' in sheet1_xml
