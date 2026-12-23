"""OOXML (.xlsx) ve CSV okuyucu katmanı (loader.py) birim testleri."""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

from tablo_otopsi.loader import (
    WorkbookLoadError,
    _shift_formula,
    load_csv,
    load_workbook,
    load_xlsx,
)
from tablo_otopsi.models import CellDataType, SheetVisibility
from tests.fixtures_xlsx import (
    CellSpec,
    SheetSpec,
    build_xlsx,
    create_sample_pricing_xlsx,
)

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_REL_BASE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _write_custom_zip(path: Path, files: dict[str, str | bytes]) -> Path:
    with zipfile.ZipFile(path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        for name, content in files.items():
            zf.writestr(name, content)
    return path


def test_load_sample_pricing_xlsx(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "fiyat.xlsx")
    wb = load_workbook(xlsx_path)

    assert wb.file_format == "xlsx"
    assert wb.sheet_names == ["Fiyatlandirma", "Kur"]
    assert len(wb.defined_names) == 1
    assert wb.defined_names[0].name == "KDV_ORANI"
    assert wb.defined_names[0].formula == "0.2"
    assert wb.defined_names[0].scope is None

    assert len(wb.external_links) == 1
    assert wb.external_links[0].index == 1
    assert wb.external_links[0].target == "kur_kaynak.xlsx"

    pricing = wb.get_sheet("Fiyatlandirma")
    assert pricing is not None
    assert pricing.visibility == SheetVisibility.VISIBLE
    assert pricing.hidden_cols == {"C"}
    assert pricing.hidden_rows == {4}
    assert pricing.max_row == 5
    assert pricing.max_col == 6

    c2 = pricing.get_cell("C2")
    assert c2 is not None and c2.is_hidden is True and c2.value == 40
    a4 = pricing.get_cell("A4")
    assert a4 is not None and a4.is_hidden is True and a4.value == "Gizli Kampanya"
    a2 = pricing.get_cell("A2")
    assert a2 is not None and a2.is_hidden is False and a2.value == "Koli A"
    e2 = pricing.get_cell("E2")
    assert e2 is not None and e2.formula == "IF(B2>=10,0.15,0)" and e2.value == 0.0

    fx = wb.get_sheet("Kur")
    assert fx is not None
    assert fx.visibility == SheetVisibility.HIDDEN
    b1 = fx.get_cell("B1")
    assert b1 is not None and b1.formula == "[1]Kurlar!B2" and b1.value == 34.5


def test_load_xlsx_all_cell_types_and_rich_text(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "tipler.xlsx"
    _write_custom_zip(
        xlsx_path,
        {
            "_rels/.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/officeDocument" '
                'Target="/xl/workbook.xml"/>'
                "</Relationships>"
            ),
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="Tipler" sheetId="1" state="veryHidden" r:id="rId1"/></sheets>'
                '<definedNames>'
                '<definedName name="YEREL_ORAN" localSheetId="0" hidden="1">0.12</definedName>'
                "</definedNames>"
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="/xl/worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{_REL_BASE}/sharedStrings" '
                'Target="sharedStrings.xml"/>'
                f'<Relationship Id="rId3" Type="{_REL_BASE}/styles" '
                'Target="styles.xml"/>'
                "</Relationships>"
            ),
            "xl/sharedStrings.xml": (
                f'<sst xmlns="{_NS_MAIN}" count="2" uniqueCount="2">'
                '<si><t xml:space="preserve">  Merhaba </t></si>'
                "<si><r><t>Zengin </t></r><r><t>Metin</t></r>"
                "<rPh><t>IGNORED</t></rPh></si>"
                "</sst>"
            ),
            "xl/styles.xml": (
                f'<styleSheet xmlns="{_NS_MAIN}">'
                '<numFmts count="1">'
                '<numFmt numFmtId="164" formatCode="dd.mm.yyyy"/>'
                "</numFmts>"
                '<cellXfs count="3">'
                '<xf numFmtId="0"/>'
                '<xf numFmtId="14"/>'
                '<xf numFmtId="164"/>'
                "</cellXfs>"
                "</styleSheet>"
            ),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{_NS_MAIN}">'
                "<cols>"
                '<col min="2" max="4" hidden="1"/>'
                '<col min="10" max="16384" hidden="1"/>'
                "</cols>"
                "<sheetData>"
                '<row r="1">'
                '<c r="A1" t="s"><v>0</v></c>'
                '<c r="B1" t="s"><v>1</v></c>'
                '<c r="C1" t="str"><f>"sonuc"</f><v>sonuc</v></c>'
                '<c r="D1" t="inlineStr"><is><r><t>Satir </t></r><r><t>Ici</t></r></is></c>'
                '<c r="E1" t="b"><v>1</v></c>'
                '<c r="F1" t="b"><v>0</v></c>'
                '<c r="G1" t="e"><v>#DIV/0!</v></c>'
                '<c r="H1" t="n"><v>42.5</v></c>'
                '<c r="I1" s="1"><v>45658</v></c>'
                '<c r="J1" s="2"><v>45659</v></c>'
                '<c r="K1" t="d"><v>2025-01-15</v></c>'
                '<c r="L1"/>'
                "</row>"
                '<row r="3" hidden="1"/>'
                "</sheetData>"
                "</worksheet>"
            ),
        },
    )

    wb = load_xlsx(xlsx_path)
    sheet = wb.get_sheet("Tipler")
    assert sheet is not None
    assert sheet.visibility == SheetVisibility.VERY_HIDDEN
    assert {"B", "C", "D", "J", "K", "L"}.issubset(sheet.hidden_cols)
    assert sheet.hidden_rows == {3}

    assert wb.defined_names[0].scope == "Tipler"
    assert wb.defined_names[0].hidden is True

    assert sheet.get_cell("A1").value == "  Merhaba "  # type: ignore[union-attr]
    assert sheet.get_cell("A1").data_type == CellDataType.STRING  # type: ignore[union-attr]
    assert sheet.get_cell("B1").value == "Zengin Metin"  # type: ignore[union-attr]
    assert sheet.get_cell("C1").value == "sonuc"  # type: ignore[union-attr]
    assert sheet.get_cell("C1").data_type == CellDataType.STRING  # type: ignore[union-attr]
    assert sheet.get_cell("D1").value == "Satir Ici"  # type: ignore[union-attr]
    assert sheet.get_cell("E1").value is True  # type: ignore[union-attr]
    assert sheet.get_cell("E1").data_type == CellDataType.BOOLEAN  # type: ignore[union-attr]
    assert sheet.get_cell("F1").value is False  # type: ignore[union-attr]
    assert sheet.get_cell("G1").value == "#DIV/0!"  # type: ignore[union-attr]
    assert sheet.get_cell("G1").data_type == CellDataType.ERROR  # type: ignore[union-attr]
    assert sheet.get_cell("H1").value == 42.5  # type: ignore[union-attr]
    assert sheet.get_cell("H1").data_type == CellDataType.NUMBER  # type: ignore[union-attr]
    assert sheet.get_cell("I1").data_type == CellDataType.DATE  # type: ignore[union-attr]
    assert sheet.get_cell("I1").number_format == "mm-dd-yy"  # type: ignore[union-attr]
    assert sheet.get_cell("J1").data_type == CellDataType.DATE  # type: ignore[union-attr]
    assert sheet.get_cell("J1").number_format == "dd.mm.yyyy"  # type: ignore[union-attr]
    assert sheet.get_cell("K1").value == "2025-01-15"  # type: ignore[union-attr]
    assert sheet.get_cell("K1").data_type == CellDataType.DATE  # type: ignore[union-attr]
    assert sheet.get_cell("L1").is_empty is True  # type: ignore[union-attr]


def test_shared_formula_expansion_and_missing_range_cells(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "paylasimli.xlsx"
    build_xlsx(
        xlsx_path,
        sheets=[
            SheetSpec(
                name="Hesap",
                cells=[
                    CellSpec("A2", 10),
                    CellSpec("B2", 2),
                    CellSpec(
                        "C2",
                        20,
                        formula="A2*$B$2",
                        shared_group="0",
                        shared_ref="C2:D4",
                        is_shared_master=True,
                    ),
                    CellSpec("A3", 15),
                    CellSpec("B3", 3),
                    CellSpec("C3", 30, formula="", shared_group="0"),
                ],
            )
        ],
    )

    wb = load_xlsx(xlsx_path)
    sheet = wb.get_sheet("Hesap")
    assert sheet is not None

    c2 = sheet.get_cell("C2")
    c3 = sheet.get_cell("C3")
    c4 = sheet.get_cell("C4")
    d2 = sheet.get_cell("D2")
    d4 = sheet.get_cell("D4")

    assert c2 is not None and c2.formula == "A2*$B$2" and c2.is_shared_formula is True
    assert c3 is not None and c3.formula == "A3*$B$2" and c3.shared_group == "0"
    assert c4 is not None and c4.formula == "A4*$B$2" and c4.is_shared_formula is True
    assert d2 is not None and d2.formula == "B2*$B$2"
    assert d4 is not None and d4.formula == "B4*$B$2"
    assert sheet.max_row == 4
    assert sheet.max_col == 4


def test_shared_formula_follower_before_master(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "sira.xlsx"
    _write_custom_zip(
        xlsx_path,
        {
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="worksheets/sheet1.xml"/>'
                "</Relationships>"
            ),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{_NS_MAIN}"><sheetData>'
                '<row r="2"><c r="C2"><f t="shared" si="7"/></c></row>'
                '<row r="3"><c r="C3"><f t="shared" ref="C2:C3" si="7">A3+B3</f></c></row>'
                "</sheetData></worksheet>"
            ),
        },
    )

    wb = load_xlsx(xlsx_path)
    sheet = wb.get_sheet("S")
    assert sheet is not None
    c2 = sheet.get_cell("C2")
    assert c2 is not None and c2.formula == "A2+B2"


def test_shift_formula_edge_cases() -> None:
    assert _shift_formula("SUM($B$2:B2)", 0, 3) == "SUM($B$2:B5)"
    assert _shift_formula('IF(A2="B2",LOG10(A2),ATAN2(A2,C2))', 1, 2) == (
        'IF(B4="B2",LOG10(B4),ATAN2(B4,D4))'
    )
    assert _shift_formula("'Aylik Rapor'!A2+Sayfa2!$B3+[1]Kurlar!C4", 1, 1) == (
        "'Aylik Rapor'!B3+Sayfa2!$B4+[1]Kurlar!D5"
    )
    assert _shift_formula("IFERROR(A2/B2,#N/A)+1E5", 0, 1) == "IFERROR(A3/B3,#N/A)+1E5"
    assert _shift_formula("Table1[Tutar]+A2", 0, 1) == "Table1[Tutar]+A3"
    assert _shift_formula("A2", -1, 0) == "#REF!"
    assert _shift_formula("A2", 0, -2) == "#REF!"


def test_load_xlsx_external_links_fallback_and_optional_parts(tmp_path: Path) -> None:
    xlsx_path = tmp_path / "ext_fallback.xlsx"
    _write_custom_zip(
        xlsx_path,
        {
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="Ana" sheetId="1" r:id="rId1"/></sheets>'
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{_REL_BASE}/externalLink" '
                'Target="externalLinks/externalLink1.xml"/>'
                "</Relationships>"
            ),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{_NS_MAIN}"><sheetData>'
                '<row r="1"><c r="A1"><v>10</v></c></row>'
                "</sheetData></worksheet>"
            ),
            "xl/externalLinks/externalLink1.xml": f'<externalLink xmlns="{_NS_MAIN}"/>',
            "xl/externalLinks/_rels/externalLink1.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/externalLinkPath" '
                'Target="dis_tablo.xlsx" TargetMode="External"/>'
                "</Relationships>"
            ),
        },
    )

    wb = load_xlsx(xlsx_path)
    assert wb.metadata == {"has_shared_strings": False, "has_styles": False}
    assert len(wb.external_links) == 1
    assert wb.external_links[0].target == "dis_tablo.xlsx"
    assert wb.get_cell("Ana", "A1").value == 10  # type: ignore[union-attr]


def test_load_csv_semicolon_turkish_and_types(tmp_path: Path) -> None:
    csv_path = tmp_path / "satis.CSV"
    content = (
        "Urun;Fiyat;Adet;Aktif;Kod;Hata;Not\n"
        "Elma;12,50;3;true;00123;#DIV/0!;\n"
        "Armut;8.75;5;FALSE;05321234567;;\"Selam;Dunya\"\n"
    )
    csv_path.write_bytes(content.encode("utf-8-sig"))

    wb = load_workbook(csv_path)
    assert wb.file_format == "csv"
    assert wb.metadata["delimiter"] == ";"
    assert wb.metadata["has_header"] is True
    assert wb.metadata["headers"] == ["Urun", "Fiyat", "Adet", "Aktif", "Kod", "Hata", "Not"]

    sheet = wb.get_sheet("satis")
    assert sheet is not None
    assert sheet.get_cell("A1").value == "Urun"  # type: ignore[union-attr]
    assert sheet.get_cell("B2").value == pytest.approx(12.5)  # type: ignore[union-attr]
    assert sheet.get_cell("B2").data_type == CellDataType.NUMBER  # type: ignore[union-attr]
    assert sheet.get_cell("C2").value == 3  # type: ignore[union-attr]
    assert sheet.get_cell("D2").value is True  # type: ignore[union-attr]
    assert sheet.get_cell("D3").value is False  # type: ignore[union-attr]
    assert sheet.get_cell("E2").value == "00123"  # type: ignore[union-attr]
    assert sheet.get_cell("E2").data_type == CellDataType.STRING  # type: ignore[union-attr]
    assert sheet.get_cell("F2").value == "#DIV/0!"  # type: ignore[union-attr]
    assert sheet.get_cell("F2").data_type == CellDataType.ERROR  # type: ignore[union-attr]
    assert sheet.get_cell("G2").is_empty is True  # type: ignore[union-attr]
    assert sheet.get_cell("G3").value == "Selam;Dunya"  # type: ignore[union-attr]


def test_load_csv_cp1254_headerless_and_empty(tmp_path: Path) -> None:
    cp1254_path = tmp_path / "turkce.csv"
    cp1254_path.write_bytes("10,20,Şeker\n30,40,Çay\n".encode("cp1254"))

    wb = load_csv(cp1254_path, sheet_name="Veri")
    assert wb.metadata["encoding"] == "cp1254"
    assert wb.metadata["has_header"] is False
    assert wb.metadata["delimiter"] == ","
    sheet = wb.get_sheet("Veri")
    assert sheet is not None
    assert sheet.get_cell("A1").value == 10  # type: ignore[union-attr]
    assert sheet.get_cell("C1").value == "Şeker"  # type: ignore[union-attr]

    empty_path = tmp_path / "bos.csv"
    empty_path.write_text("   \n", encoding="utf-8")
    empty_wb = load_csv(empty_path)
    assert empty_wb.total_cells == 0
    assert empty_wb.sheet_names == ["bos"]


def test_load_errors(tmp_path: Path) -> None:
    with pytest.raises(WorkbookLoadError):
        load_workbook(tmp_path / "yok.xlsx")

    with pytest.raises(WorkbookLoadError):
        load_workbook(tmp_path)

    unsupported = tmp_path / "eski.xls"
    unsupported.write_bytes(b"binary")
    with pytest.raises(WorkbookLoadError):
        load_workbook(unsupported)

    bad_zip = tmp_path / "bozuk.xlsx"
    bad_zip.write_bytes(b"not a zip file")
    with pytest.raises(WorkbookLoadError):
        load_xlsx(bad_zip)

    missing_wb = _write_custom_zip(tmp_path / "eksik_wb.xlsx", {"other.txt": "x"})
    with pytest.raises(WorkbookLoadError):
        load_xlsx(missing_wb)

    bad_xml = _write_custom_zip(tmp_path / "bozuk_xml.xlsx", {"xl/workbook.xml": "<workbook>"})
    with pytest.raises(WorkbookLoadError):
        load_xlsx(bad_xml)

    missing_master = _write_custom_zip(
        tmp_path / "eksik_master.xlsx",
        {
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="worksheets/sheet1.xml"/>'
                "</Relationships>"
            ),
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{_NS_MAIN}"><sheetData>'
                '<row r="1"><c r="A1"><f t="shared" si="99"/></c></row>'
                "</sheetData></worksheet>"
            ),
        },
    )
    with pytest.raises(WorkbookLoadError):
        load_xlsx(missing_master)

    bad_sst_idx = _write_custom_zip(
        tmp_path / "hatali_sst.xlsx",
        {
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="worksheets/sheet1.xml"/>'
                f'<Relationship Id="rId2" Type="{_REL_BASE}/sharedStrings" '
                'Target="sharedStrings.xml"/>'
                "</Relationships>"
            ),
            "xl/sharedStrings.xml": f'<sst xmlns="{_NS_MAIN}" count="0" uniqueCount="0"/>',
            "xl/worksheets/sheet1.xml": (
                f'<worksheet xmlns="{_NS_MAIN}"><sheetData>'
                '<row r="1"><c r="A1" t="s"><v>5</v></c></row>'
                "</sheetData></worksheet>"
            ),
        },
    )
    with pytest.raises(WorkbookLoadError):
        load_xlsx(bad_sst_idx)

    missing_sheet = _write_custom_zip(
        tmp_path / "eksik_sayfa.xlsx",
        {
            "xl/workbook.xml": (
                f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
                '<sheets><sheet name="S" sheetId="1" r:id="rId1"/></sheets>'
                "</workbook>"
            ),
            "xl/_rels/workbook.xml.rels": (
                f'<Relationships xmlns="{_NS_PKG_REL}">'
                f'<Relationship Id="rId1" Type="{_REL_BASE}/worksheet" '
                'Target="worksheets/yok.xml"/>'
                "</Relationships>"
            ),
        },
    )
    with pytest.raises(WorkbookLoadError):
        load_xlsx(missing_sheet)
