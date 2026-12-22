"""Dış kütüphane kullanmadan geçerli .xlsx (ZIP+XML) test dosyaları üreten yardımcı modül."""

from __future__ import annotations

import zipfile
from dataclasses import dataclass, field
from pathlib import Path
from typing import Any
from xml.sax.saxutils import escape, quoteattr

from tablo_otopsi.models import column_letter_to_index, parse_cell_ref

_NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_NS_PKG_REL = "http://schemas.openxmlformats.org/package/2006/relationships"
_NS_CT = "http://schemas.openxmlformats.org/package/2006/content-types"

_REL_OFFICE_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
_REL_WORKSHEET = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet"
_REL_SHARED_STRINGS = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
)
_REL_STYLES = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
_REL_EXT_LINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLink"
_REL_EXT_LINK_PATH = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath"
)


@dataclass(slots=True)
class CellSpec:
    """Test .xlsx dosyasındaki tek bir hücre tanımı."""

    ref: str
    value: Any = None
    formula: str | None = None
    data_type: str | None = None
    shared_group: str | None = None
    shared_ref: str | None = None
    is_shared_master: bool = False


@dataclass(slots=True)
class SheetSpec:
    """Test .xlsx dosyasındaki tek bir sayfa tanımı."""

    name: str
    cells: list[CellSpec] = field(default_factory=list)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_cols: set[str] = field(default_factory=set)
    visibility: str = "visible"


@dataclass(slots=True)
class ExternalLinkSpec:
    """Test .xlsx dosyasındaki harici bağlantı tanımı."""

    target: str
    index: int = 1


@dataclass(slots=True)
class DefinedNameSpec:
    """Test .xlsx dosyasındaki tanımlı ad."""

    name: str
    formula: str
    local_sheet_id: int | None = None
    hidden: bool = False


class _SharedStringTable:
    """Paylaşımlı metin tablosu (sharedStrings.xml) oluşturucu."""

    def __init__(self) -> None:
        self._strings: list[str] = []
        self._index: dict[str, int] = {}

    def add(self, text: str) -> int:
        if text not in self._index:
            self._index[text] = len(self._strings)
            self._strings.append(text)
        return self._index[text]

    def to_xml(self) -> str:
        count = len(self._strings)
        items = "".join(
            f'<si><t xml:space="preserve">{escape(text)}</t></si>' for text in self._strings
        )
        return (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            f'<sst xmlns="{_NS_MAIN}" count="{count}" uniqueCount="{count}">'
            f"{items}</sst>"
        )


def _infer_cell_xml(spec: CellSpec, sst: _SharedStringTable) -> str:
    """Tek bir CellSpec kaydını SpreadsheetML <c> öğesine dönüştürür."""
    col_letter, row_num = parse_cell_ref(spec.ref)
    ref = f"{col_letter}{row_num}"
    cell_type = spec.data_type
    value_xml = ""

    if spec.value is not None:
        if cell_type == "e" or (
            isinstance(spec.value, str)
            and spec.value.startswith("#")
            and spec.value.endswith(("!", "A"))
        ):
            cell_type = "e"
            value_xml = f"<v>{escape(str(spec.value))}</v>"
        elif cell_type == "b" or isinstance(spec.value, bool):
            cell_type = "b"
            value_xml = f"<v>{1 if spec.value else 0}</v>"
        elif isinstance(spec.value, (int, float)):
            value_xml = f"<v>{spec.value}</v>"
        elif isinstance(spec.value, str):
            if spec.formula is not None:
                cell_type = "str"
                value_xml = f"<v>{escape(spec.value)}</v>"
            else:
                cell_type = "s"
                idx = sst.add(spec.value)
                value_xml = f"<v>{idx}</v>"
        else:
            cell_type = "str"
            value_xml = f"<v>{escape(str(spec.value))}</v>"

    formula_xml = ""
    if spec.formula is not None:
        raw_formula = spec.formula.lstrip("=")
        attrs: list[str] = []
        if spec.shared_group is not None:
            attrs.append('t="shared"')
            attrs.append(f"si={quoteattr(spec.shared_group)}")
            if spec.is_shared_master and spec.shared_ref is not None:
                attrs.append(f"ref={quoteattr(spec.shared_ref)}")
        attr_str = f" {' '.join(attrs)}" if attrs else ""
        if raw_formula:
            formula_xml = f"<f{attr_str}>{escape(raw_formula)}</f>"
        else:
            formula_xml = f"<f{attr_str}/>"

    type_attr = f' t="{cell_type}"' if cell_type else ""
    if not formula_xml and not value_xml:
        return f'<c r="{ref}"{type_attr}/>'
    return f'<c r="{ref}"{type_attr}>{formula_xml}{value_xml}</c>'


def _build_worksheet_xml(sheet: SheetSpec, sst: _SharedStringTable) -> str:
    """SheetSpec tanımını geçerli worksheet XML belgesine çevirir."""
    cols_xml = ""
    if sheet.hidden_cols:
        col_entries: list[str] = []
        for col_letter in sorted(sheet.hidden_cols, key=column_letter_to_index):
            idx = column_letter_to_index(col_letter)
            col_entries.append(f'<col min="{idx}" max="{idx}" width="0" hidden="1"/>')
        cols_xml = f"<cols>{''.join(col_entries)}</cols>"

    rows_map: dict[int, list[CellSpec]] = {}
    for cell in sheet.cells:
        _, row_num = parse_cell_ref(cell.ref)
        rows_map.setdefault(row_num, []).append(cell)

    for hidden_row in sheet.hidden_rows:
        rows_map.setdefault(hidden_row, [])

    row_xml_parts: list[str] = []
    for row_num in sorted(rows_map):
        row_cells = sorted(
            rows_map[row_num],
            key=lambda c: column_letter_to_index(parse_cell_ref(c.ref)[0]),
        )
        hidden_attr = ' hidden="1"' if row_num in sheet.hidden_rows else ""
        if row_cells:
            cells_str = "".join(_infer_cell_xml(cell, sst) for cell in row_cells)
            row_xml_parts.append(f'<row r="{row_num}"{hidden_attr}>{cells_str}</row>')
        else:
            row_xml_parts.append(f'<row r="{row_num}"{hidden_attr}/>')

    sheet_data_xml = f"<sheetData>{''.join(row_xml_parts)}</sheetData>"
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<worksheet xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
        f"{cols_xml}{sheet_data_xml}"
        "</worksheet>"
    )


def _build_content_types_xml(sheet_count: int, ext_link_count: int) -> str:
    base_ct = "application/vnd.openxmlformats-officedocument.spreadsheetml"
    overrides = [
        f'<Override PartName="/xl/workbook.xml" ContentType="{base_ct}.sheet.main+xml"/>',
        f'<Override PartName="/xl/styles.xml" ContentType="{base_ct}.styles+xml"/>',
        f'<Override PartName="/xl/sharedStrings.xml" ContentType="{base_ct}.sharedStrings+xml"/>',
    ]
    for i in range(1, sheet_count + 1):
        overrides.append(
            f'<Override PartName="/xl/worksheets/sheet{i}.xml" '
            f'ContentType="{base_ct}.worksheet+xml"/>'
        )
    for i in range(1, ext_link_count + 1):
        overrides.append(
            f'<Override PartName="/xl/externalLinks/externalLink{i}.xml" '
            f'ContentType="{base_ct}.externalLink+xml"/>'
        )

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Types xmlns="{_NS_CT}">'
        '<Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        f"{''.join(overrides)}"
        "</Types>"
    )


def _build_root_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PKG_REL}">'
        f'<Relationship Id="rId1" Type="{_REL_OFFICE_DOC}" Target="xl/workbook.xml"/>'
        "</Relationships>"
    )


def _build_workbook_xml(
    sheets: list[SheetSpec],
    external_links: list[ExternalLinkSpec],
    defined_names: list[DefinedNameSpec],
) -> str:
    sheet_entries: list[str] = []
    for i, sheet in enumerate(sheets, start=1):
        state_attr = (
            f" state={quoteattr(sheet.visibility)}" if sheet.visibility != "visible" else ""
        )
        sheet_entries.append(
            f'<sheet name={quoteattr(sheet.name)} sheetId="{i}"{state_attr} r:id="rId{i}"/>'
        )

    ext_refs_xml = ""
    if external_links:
        base_rid = len(sheets) + 2
        refs = "".join(
            f'<externalReference r:id="rId{base_rid + idx}"/>'
            for idx in range(1, len(external_links) + 1)
        )
        ext_refs_xml = f"<externalReferences>{refs}</externalReferences>"

    defined_names_xml = ""
    if defined_names:
        dn_entries: list[str] = []
        for dn in defined_names:
            attrs = [f"name={quoteattr(dn.name)}"]
            if dn.local_sheet_id is not None:
                attrs.append(f'localSheetId="{dn.local_sheet_id}"')
            if dn.hidden:
                attrs.append('hidden="1"')
            dn_entries.append(
                f"<definedName {' '.join(attrs)}>{escape(dn.formula)}</definedName>"
            )
        defined_names_xml = f"<definedNames>{''.join(dn_entries)}</definedNames>"

    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
        f"<sheets>{''.join(sheet_entries)}</sheets>"
        f"{ext_refs_xml}{defined_names_xml}"
        "</workbook>"
    )


def _build_workbook_rels_xml(sheet_count: int, ext_link_count: int) -> str:
    rels = [
        f'<Relationship Id="rId{i}" Type="{_REL_WORKSHEET}" Target="worksheets/sheet{i}.xml"/>'
        for i in range(1, sheet_count + 1)
    ]
    styles_rid = sheet_count + 1
    sst_rid = sheet_count + 2
    rels.append(f'<Relationship Id="rId{styles_rid}" Type="{_REL_STYLES}" Target="styles.xml"/>')
    rels.append(
        f'<Relationship Id="rId{sst_rid}" Type="{_REL_SHARED_STRINGS}" Target="sharedStrings.xml"/>'
    )
    for i in range(1, ext_link_count + 1):
        ext_rid = sst_rid + i
        rels.append(
            f'<Relationship Id="rId{ext_rid}" Type="{_REL_EXT_LINK}" '
            f'Target="externalLinks/externalLink{i}.xml"/>'
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PKG_REL}">'
        f"{''.join(rels)}"
        "</Relationships>"
    )


def _build_styles_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{_NS_MAIN}">'
        '<fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>'
        '<fills count="1"><fill><patternFill patternType="none"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        "</cellStyleXfs>"
        '<cellXfs count="1">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        "</cellXfs>"
        "</styleSheet>"
    )


def _build_external_link_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<externalLink xmlns="{_NS_MAIN}" xmlns:r="{_NS_REL}">'
        '<externalBook r:id="rId1"/>'
        "</externalLink>"
    )


def _build_external_link_rels_xml(target: str) -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{_NS_PKG_REL}">'
        f'<Relationship Id="rId1" Type="{_REL_EXT_LINK_PATH}" '
        f"Target={quoteattr(target)} TargetMode=\"External\"/>"
        "</Relationships>"
    )


def build_xlsx(
    output_path: Path | str,
    sheets: list[SheetSpec],
    external_links: list[ExternalLinkSpec] | None = None,
    defined_names: list[DefinedNameSpec] | None = None,
) -> Path:
    """Verilen tanımlar ile geçerli bir .xlsx dosyası oluşturur."""
    if not sheets:
        raise ValueError("En az bir çalışma sayfası tanımlanmalıdır.")

    ext_links = external_links or []
    def_names = defined_names or []
    target = Path(output_path)
    target.parent.mkdir(parents=True, exist_ok=True)

    sst = _SharedStringTable()
    sheet_xmls = [_build_worksheet_xml(sheet, sst) for sheet in sheets]

    with zipfile.ZipFile(target, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", _build_content_types_xml(len(sheets), len(ext_links)))
        zf.writestr("_rels/.rels", _build_root_rels_xml())
        zf.writestr("xl/workbook.xml", _build_workbook_xml(sheets, ext_links, def_names))
        zf.writestr(
            "xl/_rels/workbook.xml.rels",
            _build_workbook_rels_xml(len(sheets), len(ext_links)),
        )
        zf.writestr("xl/styles.xml", _build_styles_xml())
        zf.writestr("xl/sharedStrings.xml", sst.to_xml())
        for i, sheet_xml in enumerate(sheet_xmls, start=1):
            zf.writestr(f"xl/worksheets/sheet{i}.xml", sheet_xml)
        for i, ext_link in enumerate(ext_links, start=1):
            zf.writestr(f"xl/externalLinks/externalLink{i}.xml", _build_external_link_xml())
            zf.writestr(
                f"xl/externalLinks/_rels/externalLink{i}.xml.rels",
                _build_external_link_rels_xml(ext_link.target),
            )

    return target


def create_sample_pricing_xlsx(output_path: Path | str) -> Path:
    """Testler için gizli sütun, dış bağlantı ve istisna içeren örnek fiyat tablosu üretir."""
    pricing_sheet = SheetSpec(
        name="Fiyatlandirma",
        hidden_cols={"C"},
        hidden_rows={4},
        cells=[
            CellSpec("A1", "Urun"),
            CellSpec("B1", "Adet"),
            CellSpec("C1", "BirimMaliyet"),
            CellSpec("D1", "BirimFiyat"),
            CellSpec("E1", "IskontoOrani"),
            CellSpec("F1", "NetTutar"),
            CellSpec("A2", "Koli A"),
            CellSpec("B2", 5),
            CellSpec("C2", 40),
            CellSpec("D2", 100),
            CellSpec("E2", 0.0, formula="IF(B2>=10,0.15,0)"),
            CellSpec("F2", 500.0, formula="B2*D2*(1-E2)"),
            CellSpec("A3", "Koli B"),
            CellSpec("B3", 12),
            CellSpec("C3", 38),
            CellSpec("D3", 100),
            CellSpec("E3", 0.15, formula="IF(B3>=10,0.15,0)"),
            CellSpec("F3", 1020.0, formula="B3*D3*(1-E3)"),
            CellSpec("A4", "Gizli Kampanya"),
            CellSpec("B4", 20),
            CellSpec("C4", 35),
            CellSpec("D4", 90),
            CellSpec("E4", 0.25),
            CellSpec("F4", 1350.0, formula="B4*D4*(1-E4)"),
            CellSpec("A5", "Ozel Musteri"),
            CellSpec("B5", 15),
            CellSpec("C5", 40),
            CellSpec("D5", 100),
            CellSpec("E5", 0.2),
            CellSpec("F5", 1200.0, formula="B5*D5*(1-E5)"),
        ],
    )
    fx_sheet = SheetSpec(
        name="Kur",
        visibility="hidden",
        cells=[
            CellSpec("A1", "USD_TRY"),
            CellSpec("B1", 34.5, formula="[1]Kurlar!B2"),
        ],
    )
    return build_xlsx(
        output_path=output_path,
        sheets=[pricing_sheet, fx_sheet],
        external_links=[ExternalLinkSpec(target="kur_kaynak.xlsx", index=1)],
        defined_names=[DefinedNameSpec(name="KDV_ORANI", formula="0.2")],
    )
