"""Saf Python standart kütüphanesi tabanlı OOXML (.xlsx) ve CSV okuyucu katmanı."""

from __future__ import annotations

import csv
import math
import posixpath
import re
import xml.etree.ElementTree as ET
import zipfile
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from tablo_otopsi.models import (
    Cell,
    CellDataType,
    DefinedName,
    ExternalLink,
    Sheet,
    SheetVisibility,
    Workbook,
    column_letter_to_index,
    index_to_column_letter,
    parse_cell_ref,
)

_MAX_EXCEL_COL = 16384
_MAX_EXCEL_ROW = 1048576
_MAX_EAGER_HIDDEN_COL_SPAN = 512

_BUILTIN_DATE_NUM_FMT_IDS = frozenset(
    set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
)

_BUILTIN_NUM_FMTS: dict[int, str] = {
    0: "General",
    1: "0",
    2: "0.00",
    3: "#,##0",
    4: "#,##0.00",
    9: "0%",
    10: "0.00%",
    11: "0.00E+00",
    14: "mm-dd-yy",
    15: "d-mmm-yy",
    16: "d-mmm",
    17: "mmm-yy",
    18: "h:mm AM/PM",
    19: "h:mm:ss AM/PM",
    20: "h:mm",
    21: "h:mm:ss",
    22: "m/d/yy h:mm",
    45: "mm:ss",
    46: "[h]:mm:ss",
    47: "mmss.0",
    49: "@",
}

_REL_NS_CANDIDATES = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "http://purl.oclc.org/ooxml/officeDocument/relationships",
)

_ERROR_LITERALS = frozenset(
    {"#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#NULL!", "#N/A", "#SPILL!", "#CALC!"}
)

_CSV_CANDIDATE_DELIMITERS = (";", ",", "\t", "|")

_INT_RE = re.compile(r"^[+-]?\d+$")
_FLOAT_RE = re.compile(r"^[+-]?(?:(?:\d+\.\d*|\.\d+)(?:[eE][+-]?\d+)?|\d+[eE][+-]?\d+)$")
_DECIMAL_COMMA_RE = re.compile(r"^[+-]?\d+,\d+$")
_DATE_TOKEN_CLEAN_RE = re.compile(r'"[^"]*"|\[[^\]]*\]|\\.')
_DATE_LETTER_RE = re.compile(r"[ymdhs]", re.IGNORECASE)

_FORMULA_TOKEN_RE = re.compile(
    r'(?P<string>"(?:""|[^"])*")'
    r"|(?P<quoted_sheet>'(?:''|[^'])*'!)"
    r"|(?P<sheet_prefix>(?:\[\d+\])?[A-Za-z0-9_.\[\]]+!)"
    r"|(?P<error>#(?:DIV/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|N/A|SPILL!|CALC!))"
    r"|(?P<func>[A-Za-z_][A-Za-z0-9_.]*\()"
    r"|(?P<cell>(?<![A-Za-z0-9_.$])(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})"
    r"(?P<row_abs>\$?)(?P<row>[1-9]\d{0,6})(?![A-Za-z0-9_.(\[]))"
)


class WorkbookLoadError(Exception):
    """Çalışma kitabı veya CSV dosyası okunamadığında fırlatılan özel istisna."""


@dataclass(slots=True)
class _RelEntry:
    rel_id: str
    rel_type: str
    target: str
    target_mode: str = ""


@dataclass(slots=True)
class _SharedFormulaMaster:
    group_id: str
    origin_col: int
    origin_row: int
    formula: str
    ref_range: str | None = None


@dataclass(slots=True)
class _StyleInfo:
    xf_num_fmt_ids: list[int]
    custom_num_fmts: dict[int, str]

    def get_number_format(self, style_index: int | None) -> tuple[str | None, bool]:
        if style_index is None or style_index < 0 or style_index >= len(self.xf_num_fmt_ids):
            return None, False
        fmt_id = self.xf_num_fmt_ids[style_index]
        fmt_code = self.custom_num_fmts.get(fmt_id) or _BUILTIN_NUM_FMTS.get(fmt_id)
        if fmt_id in _BUILTIN_DATE_NUM_FMT_IDS:
            return fmt_code, True
        if fmt_code and _is_date_format_code(fmt_code):
            return fmt_code, True
        return fmt_code, False


def load_workbook(path: str | Path) -> Workbook:
    """Dosya uzantısına göre .xlsx veya .csv tablosunu Workbook modeline yükler."""
    target = Path(path)
    if not target.exists():
        raise WorkbookLoadError(f"Dosya bulunamadı: {target}")
    if not target.is_file():
        raise WorkbookLoadError(f"Belirtilen yol bir dosya değil: {target}")

    suffix = target.suffix.lower()
    if suffix == ".xlsx":
        return load_xlsx(target)
    if suffix == ".csv":
        return load_csv(target)
    raise WorkbookLoadError(
        f"Desteklenmeyen dosya uzantısı: {target.suffix!r}. Yalnızca .xlsx ve .csv desteklenir."
    )


def load_xlsx(path: str | Path) -> Workbook:
    """OOXML (.xlsx) dosyasını dış kütüphane kullanmadan Workbook modeline ayrıştırır."""
    target = Path(path)
    if not target.exists():
        raise WorkbookLoadError(f"Dosya bulunamadı: {target}")
    if not target.is_file():
        raise WorkbookLoadError(f"Belirtilen yol bir dosya değil: {target}")

    try:
        zf = zipfile.ZipFile(target, "r")
    except (zipfile.BadZipFile, zipfile.LargeZipFile, OSError) as exc:
        raise WorkbookLoadError(f"Geçersiz veya bozuk .xlsx (ZIP) dosyası: {target}") from exc

    with zf:
        names = set(zf.namelist())
        wb_path = _resolve_workbook_path(zf, names)
        wb_dir = posixpath.dirname(wb_path)
        wb_filename = posixpath.basename(wb_path)
        wb_rels_path = posixpath.join(wb_dir, "_rels", f"{wb_filename}.rels")

        wb_rels = _parse_relationships(zf, names, wb_rels_path) if wb_rels_path in names else {}
        wb_root = _parse_xml_member(zf, names, wb_path)

        shared_strings, has_shared_strings = _load_shared_strings(zf, names, wb_dir, wb_rels)
        style_info, has_styles = _load_styles(zf, names, wb_dir, wb_rels)

        sheets = _parse_sheets(zf, names, wb_root, wb_dir, wb_rels, shared_strings, style_info)
        sheet_names = [sheet.name for sheet in sheets]
        defined_names = _parse_defined_names(wb_root, sheet_names)
        external_links = _parse_external_links(zf, names, wb_root, wb_dir, wb_rels)

    return Workbook(
        path=str(target),
        file_format="xlsx",
        sheets=sheets,
        defined_names=defined_names,
        external_links=external_links,
        metadata={
            "has_shared_strings": has_shared_strings,
            "has_styles": has_styles,
        },
    )


def load_csv(
    path: str | Path,
    sheet_name: str | None = None,
    delimiter: str | None = None,
) -> Workbook:
    """CSV dosyasını ayraç/başlık tespiti ve tip dönüşümüyle tek sayfalık Workbook'a çevirir."""
    target = Path(path)
    if not target.exists():
        raise WorkbookLoadError(f"Dosya bulunamadı: {target}")
    if not target.is_file():
        raise WorkbookLoadError(f"Belirtilen yol bir dosya değil: {target}")

    try:
        raw_bytes = target.read_bytes()
    except OSError as exc:
        raise WorkbookLoadError(f"CSV dosyası okunamadı: {target}") from exc

    text, encoding = _decode_csv_bytes(raw_bytes, target)
    final_sheet_name = sheet_name or target.stem or "Sheet1"

    if not text.strip():
        empty_sheet = Sheet(name=final_sheet_name, index=0)
        return Workbook(
            path=str(target),
            file_format="csv",
            sheets=[empty_sheet],
            metadata={
                "delimiter": delimiter or ",",
                "has_header": False,
                "headers": [],
                "encoding": encoding,
            },
        )

    detected_delimiter = delimiter if delimiter is not None else _detect_csv_delimiter(text)
    rows = _read_csv_rows(text, detected_delimiter, target)
    has_header = _detect_csv_has_header(rows, detected_delimiter)
    headers = [cell.strip() for cell in rows[0]] if has_header and rows else []

    cells: dict[str, Cell] = {}
    max_row = 0
    max_col = 0
    for row_idx, row in enumerate(rows, start=1):
        max_row = max(max_row, row_idx)
        for col_idx, raw_val in enumerate(row, start=1):
            max_col = max(max_col, col_idx)
            col_letter = index_to_column_letter(col_idx)
            ref = f"{col_letter}{row_idx}"
            if row_idx == 1 and has_header:
                if raw_val.strip() == "":
                    value, data_type = None, CellDataType.EMPTY
                else:
                    value, data_type = raw_val.strip(), CellDataType.STRING
            else:
                value, data_type = _coerce_csv_value(raw_val, detected_delimiter)
            cells[ref] = Cell(
                sheet=final_sheet_name,
                ref=ref,
                row=row_idx,
                col=col_idx,
                col_letter=col_letter,
                value=value,
                data_type=data_type,
            )

    sheet = Sheet(
        name=final_sheet_name,
        index=0,
        cells=cells,
        max_row=max_row,
        max_col=max_col,
    )
    return Workbook(
        path=str(target),
        file_format="csv",
        sheets=[sheet],
        metadata={
            "delimiter": detected_delimiter,
            "has_header": has_header,
            "headers": headers,
            "encoding": encoding,
        },
    )


def _local_name(tag: str) -> str:
    if "}" in tag:
        return tag.split("}", 1)[1]
    return tag


def _find_child(elem: ET.Element, name: str) -> ET.Element | None:
    for child in elem:
        if _local_name(child.tag) == name:
            return child
    return None


def _iter_children(elem: ET.Element, name: str) -> list[ET.Element]:
    return [child for child in elem if _local_name(child.tag) == name]


def _get_rel_id(elem: ET.Element) -> str:
    for ns in _REL_NS_CANDIDATES:
        value = elem.attrib.get(f"{{{ns}}}id")
        if value:
            return value
    for key, value in elem.attrib.items():
        if key.endswith("}id") or key == "id":
            return value
    return ""


def _parse_bool_attr(raw: str | None) -> bool:
    if raw is None:
        return False
    return raw.strip().lower() in {"1", "true", "yes"}


def _parse_xml_member(zf: zipfile.ZipFile, names: set[str], member: str) -> ET.Element:
    if member not in names:
        raise WorkbookLoadError(f".xlsx arşivinde beklenen XML dosyası eksik: {member}")
    try:
        data = zf.read(member)
    except (KeyError, zipfile.BadZipFile, OSError) as exc:
        raise WorkbookLoadError(f".xlsx içindeki dosya okunamadı: {member}") from exc
    try:
        return ET.fromstring(data)
    except ET.ParseError as exc:
        raise WorkbookLoadError(f"Bozuk XML içeriği ({member}): {exc}") from exc


def _resolve_zip_path(base_dir: str, target: str) -> str:
    normalized = target.replace("\\", "/")
    if normalized.startswith("/"):
        return posixpath.normpath(normalized.lstrip("/"))
    if not base_dir:
        return posixpath.normpath(normalized)
    return posixpath.normpath(posixpath.join(base_dir, normalized))


def _parse_relationships(
    zf: zipfile.ZipFile,
    names: set[str],
    rels_path: str,
) -> dict[str, _RelEntry]:
    root = _parse_xml_member(zf, names, rels_path)
    rels: dict[str, _RelEntry] = {}
    for elem in _iter_children(root, "Relationship"):
        rel_id = elem.attrib.get("Id", "")
        rel_type = elem.attrib.get("Type", "")
        target = elem.attrib.get("Target", "")
        target_mode = elem.attrib.get("TargetMode", "")
        if rel_id:
            rels[rel_id] = _RelEntry(
                rel_id=rel_id,
                rel_type=rel_type,
                target=target,
                target_mode=target_mode,
            )
    return rels


def _resolve_workbook_path(zf: zipfile.ZipFile, names: set[str]) -> str:
    root_rels_path = "_rels/.rels"
    if root_rels_path in names:
        rels = _parse_relationships(zf, names, root_rels_path)
        for entry in rels.values():
            if entry.rel_type.endswith("/officeDocument"):
                resolved = _resolve_zip_path("", entry.target)
                if resolved in names:
                    return resolved
                raise WorkbookLoadError(
                    f"Ana çalışma kitabı ilişkisi eksik dosyayı gösteriyor: {resolved}"
                )
    if "xl/workbook.xml" in names:
        return "xl/workbook.xml"
    raise WorkbookLoadError(".xlsx arşivinde xl/workbook.xml bulunamadı.")


def _extract_rich_text(container: ET.Element) -> str:
    """<si> veya <is> öğesinden fonetik ipuçlarını (<rPh>) atlayarak metin çıkarır."""
    parts: list[str] = []
    for child in container:
        tag = _local_name(child.tag)
        if tag == "t":
            parts.append(child.text or "")
        elif tag == "r":
            for run_child in child:
                if _local_name(run_child.tag) == "t":
                    parts.append(run_child.text or "")
    return "".join(parts)


def _load_shared_strings(
    zf: zipfile.ZipFile,
    names: set[str],
    wb_dir: str,
    wb_rels: dict[str, _RelEntry],
) -> tuple[list[str], bool]:
    sst_path: str | None = None
    for entry in wb_rels.values():
        if entry.rel_type.endswith("/sharedStrings"):
            candidate = _resolve_zip_path(wb_dir, entry.target)
            if candidate in names:
                sst_path = candidate
                break
    if sst_path is None:
        fallback = _resolve_zip_path(wb_dir, "sharedStrings.xml")
        if fallback in names:
            sst_path = fallback

    if sst_path is None:
        return [], False

    root = _parse_xml_member(zf, names, sst_path)
    strings = [_extract_rich_text(si) for si in _iter_children(root, "si")]
    return strings, True


def _is_date_format_code(fmt_code: str) -> bool:
    cleaned = _DATE_TOKEN_CLEAN_RE.sub("", fmt_code)
    cleaned = cleaned.replace("General", "").replace("general", "")
    return bool(_DATE_LETTER_RE.search(cleaned))


def _load_styles(
    zf: zipfile.ZipFile,
    names: set[str],
    wb_dir: str,
    wb_rels: dict[str, _RelEntry],
) -> tuple[_StyleInfo, bool]:
    styles_path: str | None = None
    for entry in wb_rels.values():
        if entry.rel_type.endswith("/styles"):
            candidate = _resolve_zip_path(wb_dir, entry.target)
            if candidate in names:
                styles_path = candidate
                break
    if styles_path is None:
        fallback = _resolve_zip_path(wb_dir, "styles.xml")
        if fallback in names:
            styles_path = fallback

    if styles_path is None:
        return _StyleInfo(xf_num_fmt_ids=[], custom_num_fmts={}), False

    root = _parse_xml_member(zf, names, styles_path)
    custom_num_fmts: dict[int, str] = {}
    num_fmts_elem = _find_child(root, "numFmts")
    if num_fmts_elem is not None:
        for fmt in _iter_children(num_fmts_elem, "numFmt"):
            fmt_id_str = fmt.attrib.get("numFmtId")
            fmt_code = fmt.attrib.get("formatCode", "")
            if fmt_id_str is not None and fmt_id_str.isdigit():
                custom_num_fmts[int(fmt_id_str)] = fmt_code

    xf_num_fmt_ids: list[int] = []
    cell_xfs_elem = _find_child(root, "cellXfs")
    if cell_xfs_elem is not None:
        for xf in _iter_children(cell_xfs_elem, "xf"):
            fmt_id_str = xf.attrib.get("numFmtId", "0")
            xf_num_fmt_ids.append(int(fmt_id_str) if fmt_id_str.isdigit() else 0)

    return _StyleInfo(xf_num_fmt_ids=xf_num_fmt_ids, custom_num_fmts=custom_num_fmts), True


def _parse_visibility(raw_state: str | None) -> SheetVisibility:
    if raw_state == SheetVisibility.HIDDEN.value:
        return SheetVisibility.HIDDEN
    if raw_state == SheetVisibility.VERY_HIDDEN.value:
        return SheetVisibility.VERY_HIDDEN
    return SheetVisibility.VISIBLE


def _parse_numeric_text(raw: str) -> int | float | None:
    stripped = raw.strip()
    if not stripped:
        return None
    if _INT_RE.match(stripped):
        return int(stripped)
    try:
        value = float(stripped)
    except ValueError:
        return None
    if not math.isfinite(value):
        return None
    return value


def _parse_cell_value(
    cell_elem: ET.Element,
    cell_type: str | None,
    shared_strings: list[str],
    is_date_fmt: bool,
    sheet_name: str,
    ref: str,
) -> tuple[Any, CellDataType]:
    if cell_type == "inlineStr":
        is_elem = _find_child(cell_elem, "is")
        if is_elem is None:
            return None, CellDataType.EMPTY
        return _extract_rich_text(is_elem), CellDataType.STRING

    v_elem = _find_child(cell_elem, "v")
    v_text = v_elem.text if v_elem is not None and v_elem.text is not None else ""
    if v_elem is None or (v_text == "" and cell_type not in {"str", "inlineStr"}):
        return None, CellDataType.EMPTY

    if cell_type == "s":
        try:
            sst_idx = int(v_text.strip())
        except ValueError as exc:
            raise WorkbookLoadError(
                f"Geçersiz paylaşımlı metin indeksi ({sheet_name}!{ref}): {v_text!r}"
            ) from exc
        if sst_idx < 0 or sst_idx >= len(shared_strings):
            raise WorkbookLoadError(
                f"Paylaşımlı metin indeksi sınır dışında ({sheet_name}!{ref}): {sst_idx}"
            )
        return shared_strings[sst_idx], CellDataType.STRING

    if cell_type == "str":
        return v_text, CellDataType.STRING

    if cell_type == "b":
        return _parse_bool_attr(v_text), CellDataType.BOOLEAN

    if cell_type == "e":
        return v_text.strip(), CellDataType.ERROR

    if cell_type == "d":
        return v_text.strip(), CellDataType.DATE

    num_val = _parse_numeric_text(v_text)
    if num_val is not None:
        return num_val, (CellDataType.DATE if is_date_fmt else CellDataType.NUMBER)

    if cell_type == "n":
        return v_text, CellDataType.STRING

    return v_text, CellDataType.STRING


def _expand_range_refs(ref_spec: str) -> list[tuple[int, int]]:
    """'C2:C5' veya 'C2:D4 E2' gibi aralık metnini (col_idx, row_num) listesine çevirir."""
    coords: list[tuple[int, int]] = []
    for token in ref_spec.strip().split():
        if ":" in token:
            start_ref, end_ref = token.split(":", 1)
            start_col_letter, start_row = parse_cell_ref(start_ref)
            end_col_letter, end_row = parse_cell_ref(end_ref)
            c1, c2 = sorted(
                (
                    column_letter_to_index(start_col_letter),
                    column_letter_to_index(end_col_letter),
                )
            )
            r1, r2 = sorted((start_row, end_row))
            for row in range(r1, r2 + 1):
                for col in range(c1, c2 + 1):
                    coords.append((col, row))
        else:
            col_letter, row = parse_cell_ref(token)
            coords.append((column_letter_to_index(col_letter), row))
    return coords


def _shift_formula(formula: str, col_delta: int, row_delta: int) -> str:
    """Paylaşımlı formülü göreli (col_delta, row_delta) kaydırması ile yeni hücreye uyarlar."""
    if col_delta == 0 and row_delta == 0:
        return formula

    def _replace(match: re.Match[str]) -> str:
        if match.group("cell") is None:
            return match.group(0)

        col_abs = match.group("col_abs")
        col_letters = match.group("col")
        row_abs = match.group("row_abs")
        row_digits = match.group("row")

        col_idx = column_letter_to_index(col_letters)
        row_idx = int(row_digits)
        if col_idx > _MAX_EXCEL_COL or row_idx > _MAX_EXCEL_ROW:
            return match.group(0)

        new_col = col_idx if col_abs else col_idx + col_delta
        new_row = row_idx if row_abs else row_idx + row_delta
        if new_col < 1 or new_col > _MAX_EXCEL_COL or new_row < 1 or new_row > _MAX_EXCEL_ROW:
            return "#REF!"

        return f"{col_abs}{index_to_column_letter(new_col)}{row_abs}{new_row}"

    return _FORMULA_TOKEN_RE.sub(_replace, formula)


def _expand_shared_formulas(
    sheet: Sheet,
    masters: dict[str, _SharedFormulaMaster],
    followers: list[tuple[Cell, str]],
) -> None:
    """Paylaşımlı formül takipçilerini ve hedef aralık hücrelerini göreli kaydırmayla doldurur."""
    for cell, group_id in followers:
        master = masters.get(group_id)
        if master is None:
            raise WorkbookLoadError(
                f"Paylaşımlı formül grubu bulunamadı ({sheet.name}!{cell.ref}): si={group_id!r}"
            )
        col_delta = cell.col - master.origin_col
        row_delta = cell.row - master.origin_row
        cell.formula = _shift_formula(master.formula, col_delta, row_delta)
        cell.is_shared_formula = True
        cell.shared_group = group_id

    for group_id, master in masters.items():
        if not master.ref_range:
            continue
        try:
            coords = _expand_range_refs(master.ref_range)
        except ValueError as exc:
            raise WorkbookLoadError(
                f"Geçersiz paylaşımlı formül aralığı ({sheet.name}, si={group_id!r}): "
                f"{master.ref_range!r}"
            ) from exc

        for col_idx, row_num in coords:
            if col_idx == master.origin_col and row_num == master.origin_row:
                continue
            col_letter = index_to_column_letter(col_idx)
            ref = f"{col_letter}{row_num}"
            col_delta = col_idx - master.origin_col
            row_delta = row_num - master.origin_row
            shifted = _shift_formula(master.formula, col_delta, row_delta)

            existing = sheet.cells.get(ref)
            if existing is None:
                sheet.cells[ref] = Cell(
                    sheet=sheet.name,
                    ref=ref,
                    row=row_num,
                    col=col_idx,
                    col_letter=col_letter,
                    value=None,
                    formula=shifted,
                    data_type=CellDataType.EMPTY,
                    is_hidden=(row_num in sheet.hidden_rows or col_letter in sheet.hidden_cols),
                    is_shared_formula=True,
                    shared_group=group_id,
                )
                sheet.max_row = max(sheet.max_row, row_num)
                sheet.max_col = max(sheet.max_col, col_idx)
            elif not existing.has_formula:
                existing.formula = shifted
                existing.is_shared_formula = True
                existing.shared_group = group_id


def _parse_single_worksheet(
    ws_root: ET.Element,
    sheet_name: str,
    sheet_index: int,
    visibility: SheetVisibility,
    shared_strings: list[str],
    style_info: _StyleInfo,
) -> Sheet:
    hidden_cols: set[str] = set()
    deferred_hidden_col_ranges: list[tuple[int, int]] = []
    cols_elem = _find_child(ws_root, "cols")
    if cols_elem is not None:
        for col_elem in _iter_children(cols_elem, "col"):
            if not _parse_bool_attr(col_elem.attrib.get("hidden")):
                continue
            min_str = col_elem.attrib.get("min")
            max_str = col_elem.attrib.get("max")
            if not (min_str and max_str and min_str.isdigit() and max_str.isdigit()):
                continue
            c_min, c_max = int(min_str), int(max_str)
            if c_min < 1 or c_max < c_min:
                continue
            if c_max - c_min + 1 <= _MAX_EAGER_HIDDEN_COL_SPAN:
                for col_idx in range(c_min, min(c_max, _MAX_EXCEL_COL) + 1):
                    hidden_cols.add(index_to_column_letter(col_idx))
            else:
                deferred_hidden_col_ranges.append((c_min, min(c_max, _MAX_EXCEL_COL)))

    hidden_rows: set[int] = set()
    cells: dict[str, Cell] = {}
    max_row = 0
    max_col = 0
    masters: dict[str, _SharedFormulaMaster] = {}
    followers: list[tuple[Cell, str]] = []

    sheet_data = _find_child(ws_root, "sheetData")
    if sheet_data is not None:
        last_row_num = 0
        for row_elem in _iter_children(sheet_data, "row"):
            r_attr = row_elem.attrib.get("r")
            row_num = int(r_attr) if r_attr and r_attr.isdigit() else last_row_num + 1
            last_row_num = row_num
            max_row = max(max_row, row_num)
            if _parse_bool_attr(row_elem.attrib.get("hidden")):
                hidden_rows.add(row_num)

            last_col_idx = 0
            for c_elem in _iter_children(row_elem, "c"):
                ref_attr = c_elem.attrib.get("r")
                if ref_attr:
                    try:
                        col_letter, cell_row_num = parse_cell_ref(ref_attr)
                    except ValueError as exc:
                        raise WorkbookLoadError(
                            f"Geçersiz hücre referansı ({sheet_name}): {ref_attr!r}"
                        ) from exc
                    col_idx = column_letter_to_index(col_letter)
                else:
                    col_idx = last_col_idx + 1
                    col_letter = index_to_column_letter(col_idx)
                    cell_row_num = row_num
                last_col_idx = col_idx
                ref = f"{col_letter}{cell_row_num}"
                max_row = max(max_row, cell_row_num)
                max_col = max(max_col, col_idx)

                s_attr = c_elem.attrib.get("s")
                style_idx = int(s_attr) if s_attr and s_attr.isdigit() else None
                number_format, is_date_fmt = style_info.get_number_format(style_idx)

                cell_type = c_elem.attrib.get("t")
                value, data_type = _parse_cell_value(
                    c_elem, cell_type, shared_strings, is_date_fmt, sheet_name, ref
                )

                f_elem = _find_child(c_elem, "f")
                formula: str | None = None
                is_shared = False
                shared_group: str | None = None
                needs_shared_resolution = False
                if f_elem is not None:
                    f_type = f_elem.attrib.get("t")
                    raw_formula = (f_elem.text or "").strip().lstrip("=")
                    if f_type == "shared":
                        is_shared = True
                        shared_group = f_elem.attrib.get("si", "")
                        shared_ref = f_elem.attrib.get("ref")
                        if raw_formula:
                            formula = raw_formula
                            if shared_group not in masters or shared_ref:
                                masters[shared_group] = _SharedFormulaMaster(
                                    group_id=shared_group,
                                    origin_col=col_idx,
                                    origin_row=cell_row_num,
                                    formula=raw_formula,
                                    ref_range=shared_ref,
                                )
                        else:
                            needs_shared_resolution = True
                    elif raw_formula:
                        formula = raw_formula

                cell = Cell(
                    sheet=sheet_name,
                    ref=ref,
                    row=cell_row_num,
                    col=col_idx,
                    col_letter=col_letter,
                    value=value,
                    formula=formula,
                    data_type=data_type,
                    number_format=number_format,
                    is_hidden=False,
                    is_shared_formula=is_shared,
                    shared_group=shared_group,
                )
                cells[ref] = cell
                if needs_shared_resolution and shared_group is not None:
                    followers.append((cell, shared_group))

    if deferred_hidden_col_ranges:
        for cell in cells.values():
            for c_min, c_max in deferred_hidden_col_ranges:
                if c_min <= cell.col <= c_max:
                    hidden_cols.add(cell.col_letter)
                    break

    sheet = Sheet(
        name=sheet_name,
        index=sheet_index,
        visibility=visibility,
        cells=cells,
        hidden_rows=hidden_rows,
        hidden_cols=hidden_cols,
        max_row=max_row,
        max_col=max_col,
    )

    if masters or followers:
        _expand_shared_formulas(sheet, masters, followers)

    for cell in sheet.cells.values():
        cell.is_hidden = cell.row in sheet.hidden_rows or cell.col_letter in sheet.hidden_cols

    return sheet


def _parse_sheets(
    zf: zipfile.ZipFile,
    names: set[str],
    wb_root: ET.Element,
    wb_dir: str,
    wb_rels: dict[str, _RelEntry],
    shared_strings: list[str],
    style_info: _StyleInfo,
) -> list[Sheet]:
    sheets_elem = _find_child(wb_root, "sheets")
    if sheets_elem is None:
        raise WorkbookLoadError("workbook.xml içinde <sheets> bölümü bulunamadı.")

    sheets: list[Sheet] = []
    for idx, sheet_elem in enumerate(_iter_children(sheets_elem, "sheet")):
        sheet_name = sheet_elem.attrib.get("name", f"Sheet{idx + 1}")
        visibility = _parse_visibility(sheet_elem.attrib.get("state"))
        rel_id = _get_rel_id(sheet_elem)
        rel_entry = wb_rels.get(rel_id)
        if rel_entry is None:
            raise WorkbookLoadError(
                f"Sayfa ilişkisi bulunamadı ({sheet_name!r}, r:id={rel_id!r})."
            )
        sheet_path = _resolve_zip_path(wb_dir, rel_entry.target)
        ws_root = _parse_xml_member(zf, names, sheet_path)
        sheets.append(
            _parse_single_worksheet(
                ws_root,
                sheet_name,
                idx,
                visibility,
                shared_strings,
                style_info,
            )
        )
    return sheets


def _parse_defined_names(wb_root: ET.Element, sheet_names: list[str]) -> list[DefinedName]:
    dn_container = _find_child(wb_root, "definedNames")
    if dn_container is None:
        return []

    result: list[DefinedName] = []
    for dn_elem in _iter_children(dn_container, "definedName"):
        name = dn_elem.attrib.get("name", "")
        if not name:
            continue
        formula = (dn_elem.text or "").strip()
        local_id_attr = dn_elem.attrib.get("localSheetId")
        scope: str | None = None
        if local_id_attr is not None and local_id_attr.isdigit():
            local_idx = int(local_id_attr)
            if 0 <= local_idx < len(sheet_names):
                scope = sheet_names[local_idx]
            else:
                scope = local_id_attr
        hidden = _parse_bool_attr(dn_elem.attrib.get("hidden"))
        result.append(DefinedName(name=name, formula=formula, scope=scope, hidden=hidden))
    return result


def _extract_external_link_target(
    zf: zipfile.ZipFile,
    names: set[str],
    ext_xml_path: str,
) -> str:
    ext_dir = posixpath.dirname(ext_xml_path)
    ext_filename = posixpath.basename(ext_xml_path)
    ext_rels_path = posixpath.join(ext_dir, "_rels", f"{ext_filename}.rels")
    if ext_rels_path not in names:
        return ext_xml_path

    ext_rels = _parse_relationships(zf, names, ext_rels_path)
    for entry in ext_rels.values():
        if entry.rel_type.endswith("/externalLinkPath") or entry.target_mode == "External":
            return entry.target
    for entry in ext_rels.values():
        if entry.target:
            return entry.target
    return ext_xml_path


def _parse_external_links(
    zf: zipfile.ZipFile,
    names: set[str],
    wb_root: ET.Element,
    wb_dir: str,
    wb_rels: dict[str, _RelEntry],
) -> list[ExternalLink]:
    links: list[ExternalLink] = []
    seen_rids: set[str] = set()

    ext_refs_elem = _find_child(wb_root, "externalReferences")
    if ext_refs_elem is not None:
        ext_ref_elems = _iter_children(ext_refs_elem, "externalReference")
        for idx, ext_ref in enumerate(ext_ref_elems, start=1):
            rel_id = _get_rel_id(ext_ref)
            rel_entry = wb_rels.get(rel_id)
            if rel_entry is None:
                links.append(
                    ExternalLink(
                        index=idx,
                        target="",
                        relation_id=rel_id,
                        description="Eksik dış bağlantı ilişkisi",
                    )
                )
                continue
            seen_rids.add(rel_id)
            ext_xml_path = _resolve_zip_path(wb_dir, rel_entry.target)
            target = _extract_external_link_target(zf, names, ext_xml_path)
            links.append(ExternalLink(index=idx, target=target, relation_id=rel_id))

    extra_idx = len(links) + 1
    for rel_id, rel_entry in sorted(wb_rels.items()):
        if rel_id in seen_rids or not rel_entry.rel_type.endswith("/externalLink"):
            continue
        ext_xml_path = _resolve_zip_path(wb_dir, rel_entry.target)
        target = _extract_external_link_target(zf, names, ext_xml_path)
        links.append(ExternalLink(index=extra_idx, target=target, relation_id=rel_id))
        extra_idx += 1

    return links


def _decode_csv_bytes(raw_bytes: bytes, target: Path) -> tuple[str, str]:
    for encoding in ("utf-8-sig", "cp1254"):
        try:
            return raw_bytes.decode(encoding), encoding
        except UnicodeDecodeError:
            continue
    raise WorkbookLoadError(f"CSV dosya kodlaması çözümlenemedi: {target}")


def _count_delimiter_outside_quotes(line: str, delimiter: str) -> int:
    count = 0
    in_quotes = False
    i = 0
    length = len(line)
    while i < length:
        ch = line[i]
        if ch == '"':
            if in_quotes and i + 1 < length and line[i + 1] == '"':
                i += 2
                continue
            in_quotes = not in_quotes
        elif ch == delimiter and not in_quotes:
            count += 1
        i += 1
    return count


def _detect_csv_delimiter(text: str) -> str:
    sample_lines = [line for line in text.splitlines() if line.strip()][:10]
    if not sample_lines:
        return ","

    best_delim: str | None = None
    best_score: tuple[int, int, int] = (-1, -1, -1)
    for delim in _CSV_CANDIDATE_DELIMITERS:
        counts = [_count_delimiter_outside_quotes(line, delim) for line in sample_lines]
        if not any(c > 0 for c in counts):
            continue
        consistent = 1 if len(set(counts)) == 1 else 0
        min_count = min(counts)
        total_count = sum(counts)
        score = (consistent, min_count, total_count)
        if score > best_score:
            best_score = score
            best_delim = delim

    if best_delim is not None:
        return best_delim

    sample = "\n".join(sample_lines)
    try:
        dialect = csv.Sniffer().sniff(sample, delimiters="".join(_CSV_CANDIDATE_DELIMITERS))
        return dialect.delimiter
    except csv.Error:
        return ","


def _read_csv_rows(text: str, delimiter: str, target: Path) -> list[list[str]]:
    try:
        reader = csv.reader(text.splitlines(), delimiter=delimiter)
        return [row for row in reader if row]
    except csv.Error as exc:
        raise WorkbookLoadError(f"Bozuk CSV içeriği ({target}): {exc}") from exc


def _coerce_csv_value(raw: str, delimiter: str) -> tuple[Any, CellDataType]:
    stripped = raw.strip()
    if stripped == "":
        return None, CellDataType.EMPTY

    if stripped in _ERROR_LITERALS:
        return stripped, CellDataType.ERROR

    lowered = stripped.lower()
    if lowered == "true":
        return True, CellDataType.BOOLEAN
    if lowered == "false":
        return False, CellDataType.BOOLEAN

    if _INT_RE.match(stripped):
        digits = stripped.lstrip("+-")
        if len(digits) > 1 and digits.startswith("0"):
            return stripped, CellDataType.STRING
        return int(stripped), CellDataType.NUMBER

    if _FLOAT_RE.match(stripped):
        value = float(stripped)
        if math.isfinite(value):
            return value, CellDataType.NUMBER

    if delimiter == ";" and _DECIMAL_COMMA_RE.match(stripped):
        value = float(stripped.replace(",", "."))
        if math.isfinite(value):
            return value, CellDataType.NUMBER

    return stripped, CellDataType.STRING


def _detect_csv_has_header(rows: list[list[str]], delimiter: str) -> bool:
    if not rows:
        return False

    first_row = rows[0]
    first_types = [_coerce_csv_value(cell, delimiter)[1] for cell in first_row]
    if len(rows) == 1:
        return any(dt == CellDataType.STRING for dt in first_types) and not any(
            dt in {CellDataType.NUMBER, CellDataType.BOOLEAN} for dt in first_types
        )

    first_all_text = all(dt in {CellDataType.STRING, CellDataType.EMPTY} for dt in first_types)
    first_has_text = any(dt == CellDataType.STRING for dt in first_types)
    if not (first_all_text and first_has_text):
        return False

    data_rows = rows[1:20]
    for row in data_rows:
        for cell in row:
            _, dt = _coerce_csv_value(cell, delimiter)
            if dt in {CellDataType.NUMBER, CellDataType.BOOLEAN}:
                return True

    sample_text = "\n".join(delimiter.join(row) for row in rows[:20])
    try:
        return csv.Sniffer().has_header(sample_text)
    except csv.Error:
        return True
