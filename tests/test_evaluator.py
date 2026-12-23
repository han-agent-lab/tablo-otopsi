"""Deterministik Excel AST formül değerlendiricisi birim testleri."""

from __future__ import annotations

from pathlib import Path

import pytest

from tablo_otopsi.evaluator import (
    EvaluationContext,
    ExcelError,
    evaluate_formula,
    evaluate_workbook,
    is_error_code,
)
from tablo_otopsi.loader import load_xlsx
from tablo_otopsi.models import (
    Cell,
    CellDataType,
    DefinedName,
    ExternalLink,
    Sheet,
    SheetVisibility,
    Workbook,
    column_letter_to_index,
)
from tests.fixtures_xlsx import create_sample_pricing_xlsx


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
        elif isinstance(value, str) and is_error_code(value):
            data_type = CellDataType.ERROR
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


def _make_sheet(name: str, cells: list[Cell], *, index: int = 0) -> Sheet:
    max_row = max((c.row for c in cells), default=0)
    max_col = max((c.col for c in cells), default=0)
    return Sheet(
        name=name,
        index=index,
        cells={c.ref: c for c in cells},
        max_row=max_row,
        max_col=max_col,
    )


def test_arithmetic_precedence_unary_and_concat() -> None:
    assert evaluate_formula("=2+3*4") == 14
    assert evaluate_formula("=(2+3)*4") == 20
    assert evaluate_formula("=10-3-2") == 5
    assert evaluate_formula("=20/4/2") == 2.5
    assert evaluate_formula("=2^3^2") == 64  # Excel sol-ilişkili üs
    assert evaluate_formula("=-3^2") == 9  # Excel tekli eksi önceliği
    assert evaluate_formula("=-(3^2)") == -9
    assert evaluate_formula("=50%*200") == 100.0
    assert evaluate_formula("=+42") == 42
    assert evaluate_formula('="Toplam: " & 10.0 & " TL"') == "Toplam: 10 TL"
    assert evaluate_formula('=TRUE & "-" & FALSE') == "TRUE-FALSE"
    assert evaluate_formula('="5" + 3') == 8


def test_comparisons_and_excel_type_ordering() -> None:
    assert evaluate_formula("=10=10.0") is True
    assert evaluate_formula("=10<>5") is True
    assert evaluate_formula("=3<5") is True
    assert evaluate_formula("=5<=5") is True
    assert evaluate_formula("=7>4") is True
    assert evaluate_formula("=7>=8") is False
    # Metin karşılaştırmaları büyük/küçük harf duyarsızdır
    assert evaluate_formula('="Ankara"="ankara"') is True
    assert evaluate_formula('="elma"<"armut"') is False
    # Excel tip sırası: sayı < metin < mantıksal
    assert evaluate_formula('=1000<"a"') is True
    assert evaluate_formula('="z"<TRUE') is True
    assert evaluate_formula('=1="1"') is False
    assert evaluate_formula("=FALSE<TRUE") is True


def test_logical_functions_and_short_circuit() -> None:
    assert evaluate_formula("=IF(10>5, 100, 0)") == 100
    assert evaluate_formula("=IF(10<5, 100)") is False
    # Kısa devre: alınmayan daldaki sıfıra bölme hatası tetiklenmemeli
    assert evaluate_formula("=IF(0=0, 99, 10/0)") == 99
    assert evaluate_formula("=IF(1=0, 10/0, 42)") == 42

    assert evaluate_formula('=IFS(5>10, "A", 5>3, "B", TRUE, "C")') == "B"
    assert evaluate_formula('=IFS(1>2, "A", 3>4, "B")') == "#N/A"
    assert evaluate_formula("=IFS(TRUE, 7, FALSE, 1/0)") == 7

    assert evaluate_formula("=AND(TRUE, 1, 2<3)") is True
    assert evaluate_formula("=AND(TRUE, 0)") is False
    assert evaluate_formula("=AND(TRUE, 1/0)") == "#DIV/0!"
    assert evaluate_formula("=OR(FALSE, 0, 5>2)") is True
    assert evaluate_formula("=OR(FALSE, 0)") is False
    assert evaluate_formula("=NOT(FALSE)") is True
    assert evaluate_formula("=NOT(1)") is False
    assert evaluate_formula('=NOT("merhaba")') == "#VALUE!"


def test_error_propagation_and_iferror_ifna() -> None:
    assert evaluate_formula("=10/0") == "#DIV/0!"
    assert evaluate_formula("=0^-1") == "#DIV/0!"
    assert evaluate_formula("=0^0") == "#NUM!"
    assert evaluate_formula("=(-2)^0.5") == "#NUM!"
    assert evaluate_formula('="abc"+1') == "#VALUE!"
    assert evaluate_formula("=BILINMEYEN(1,2)") == "#NAME?"
    assert evaluate_formula("=TANIMSIZ_AD*2") == "#NAME?"

    assert evaluate_formula("=IFERROR(10/0, -1)") == -1
    assert evaluate_formula('=IFERROR("abc"+1, "hata")') == "hata"
    assert evaluate_formula('=IFERROR(BILINMEYEN(1), "yok")') == "yok"
    assert evaluate_formula('=IFERROR(IFS(FALSE, 1), "eslesmedi")') == "eslesmedi"
    assert evaluate_formula('=IFERROR("#N/A", "yanlis")') == "#N/A"
    assert evaluate_formula("=IFERROR(5+5, 1/0)") == 10

    assert evaluate_formula('=IFNA(#N/A, "bulunamadi")') == "bulunamadi"
    assert evaluate_formula('=IFNA(10/0, "yakalanmaz")') == "#DIV/0!"

    # Hata yayılımı
    assert evaluate_formula("=(10/0)+5") == "#DIV/0!"
    assert evaluate_formula('=(1/0)&"test"') == "#DIV/0!"
    assert evaluate_formula("=SUM(1, 10/0, 3)") == "#DIV/0!"

    # ExcelError nesnesi bağlamda gerçek hata olarak davranır
    ctx = EvaluationContext(values={"S!A1": ExcelError("#N/A")}, current_sheet="S")
    assert evaluate_formula('=IFERROR(A1, "kurtarildi")', ctx) == "kurtarildi"
    assert is_error_code(ExcelError("#DIV/0!")) is True
    assert is_error_code("#VALUE!") is True
    assert is_error_code("normal") is False


def test_math_and_aggregation_functions() -> None:
    s = _make_sheet(
        "Veri",
        [
            _cell("Veri", "A1", 1, "A", 10),
            _cell("Veri", "A2", 2, "A", 20),
            _cell("Veri", "A3", 3, "A", "metin"),
            _cell("Veri", "A4", 4, "A", True),
            _cell("Veri", "A5", 5, "A", None),
            _cell("Veri", "A6", 6, "A", 30),
        ],
    )
    wb = Workbook(path="agg.xlsx", sheets=[s])
    ctx = EvaluationContext(
        workbook=wb,
        values={
            "Veri!A1": 10,
            "Veri!A2": 20,
            "Veri!A3": "metin",
            "Veri!A4": True,
            "Veri!A5": None,
            "Veri!A6": 30,
        },
        current_sheet="Veri",
    )

    assert evaluate_formula("=SUM(A1:A6)", ctx) == 60
    assert evaluate_formula("=AVERAGE(A1:A6)", ctx) == 20.0
    assert evaluate_formula("=AVERAGE(A5)", ctx) == "#DIV/0!"
    assert evaluate_formula("=MIN(A1:A6)", ctx) == 10
    assert evaluate_formula("=MAX(A1:A6)", ctx) == 30
    assert evaluate_formula("=MIN(A5)", ctx) == 0
    assert evaluate_formula("=MAX(A5)", ctx) == 0
    assert evaluate_formula("=COUNT(A1:A6)", ctx) == 3
    assert evaluate_formula("=COUNTA(A1:A6)", ctx) == 5

    # Doğrudan argümanlarda metin/bool dönüşümü
    assert evaluate_formula('=SUM("5", TRUE, 4)') == 10
    assert evaluate_formula('=AVERAGE("10", 20)') == 15.0

    # ROUND yarıyı sıfırdan uzağa yuvarlar (banker rounding değil)
    assert evaluate_formula("=ROUND(2.5, 0)") == 3
    assert evaluate_formula("=ROUND(-2.5, 0)") == -3
    assert evaluate_formula("=ROUND(1.235, 2)") == 1.24
    assert evaluate_formula("=ROUND(1250, -2)") == 1300
    assert evaluate_formula("=ROUND(1234, -2)") == 1200

    assert evaluate_formula("=ABS(-7.5)") == 7.5
    assert evaluate_formula("=ABS(0)") == 0
    # INT sıfıra değil eksi sonsuza yuvarlar
    assert evaluate_formula("=INT(3.9)") == 3
    assert evaluate_formula("=INT(-3.1)") == -4


def test_sumif_and_countif_with_operators_and_wildcards() -> None:
    s = _make_sheet(
        "Satis",
        [
            _cell("Satis", "A1", 1, "A", "Elma"),
            _cell("Satis", "A2", 2, "A", "Armut"),
            _cell("Satis", "A3", 3, "A", "elma suyu"),
            _cell("Satis", "A4", 4, "A", "Muz"),
            _cell("Satis", "B1", 1, "B", 100),
            _cell("Satis", "B2", 2, "B", 50),
            _cell("Satis", "B3", 3, "B", 150),
            _cell("Satis", "B4", 4, "B", 20),
            _cell("Satis", "C1", 1, "C", 0, formula='COUNTIF(A1:A4,"elma*")'),
            _cell("Satis", "C2", 2, "C", 0, formula='COUNTIF(B1:B4,">=100")'),
            _cell("Satis", "C3", 3, "C", 0, formula='COUNTIF(A1:A4,"<>Armut")'),
            _cell("Satis", "C4", 4, "C", 0, formula='SUMIF(A1:A4,"elma*",B1:B4)'),
            _cell("Satis", "C5", 5, "C", 0, formula='SUMIF(B1:B4,">60")'),
            _cell("Satis", "C6", 6, "C", 0, formula='COUNTIF(A1:A4,"m?z")'),
            _cell("Satis", "C7", 7, "C", 0, formula="SUMIF(B1:B4,100)"),
        ],
    )
    res = evaluate_workbook(Workbook(path="sumif.xlsx", sheets=[s]))

    assert res.get("Satis!C1") == 2
    assert res.get("Satis!C2") == 2
    assert res.get("Satis!C3") == 3
    assert res.get("Satis!C4") == 250
    assert res.get("Satis!C5") == 250
    assert res.get("Satis!C6") == 1
    assert res.get("Satis!C7") == 100


def test_vlookup_index_and_match() -> None:
    s = _make_sheet(
        "Tablo",
        [
            _cell("Tablo", "A1", 1, "A", "KOD1"),
            _cell("Tablo", "B1", 1, "B", 10),
            _cell("Tablo", "C1", 1, "C", "Bir"),
            _cell("Tablo", "A2", 2, "A", "KOD2"),
            _cell("Tablo", "B2", 2, "B", 20),
            _cell("Tablo", "C2", 2, "C", "Iki"),
            _cell("Tablo", "A3", 3, "A", "KOD3"),
            _cell("Tablo", "B3", 3, "B", 30),
            _cell("Tablo", "C3", 3, "C", "Uc"),
            # Yaklaşık VLOOKUP için sıralı eşik tablosu
            _cell("Tablo", "E1", 1, "E", 0),
            _cell("Tablo", "F1", 1, "F", "Dusuk"),
            _cell("Tablo", "E2", 2, "E", 100),
            _cell("Tablo", "F2", 2, "F", "Orta"),
            _cell("Tablo", "E3", 3, "E", 500),
            _cell("Tablo", "F3", 3, "F", "Yuksek"),
            # Azalan MATCH(-1) için sıralı sütun
            _cell("Tablo", "G1", 1, "G", 300),
            _cell("Tablo", "G2", 2, "G", 200),
            _cell("Tablo", "G3", 3, "G", 100),
            # Formüller
            _cell("Tablo", "H1", 1, "H", None, formula='VLOOKUP("kod2",A1:C3,3,FALSE)'),
            _cell("Tablo", "H2", 2, "H", None, formula='VLOOKUP("YOK",A1:C3,2,FALSE)'),
            _cell("Tablo", "H3", 3, "H", None, formula='VLOOKUP("KOD1",A1:C3,5,FALSE)'),
            _cell("Tablo", "H4", 4, "H", None, formula="VLOOKUP(250,E1:F3,2,TRUE)"),
            _cell("Tablo", "H5", 5, "H", None, formula='VLOOKUP("KOD*",A1:C3,2,FALSE)'),
            _cell("Tablo", "H6", 6, "H", None, formula='MATCH("KOD3",A1:A3,0)'),
            _cell("Tablo", "H7", 7, "H", None, formula="MATCH(150,E1:E3,1)"),
            _cell("Tablo", "H8", 8, "H", None, formula="MATCH(150,G1:G3,-1)"),
            _cell("Tablo", "H9", 9, "H", None, formula='IFERROR(MATCH("X",A1:A3,0),-1)'),
            _cell("Tablo", "H10", 10, "H", None, formula="INDEX(A1:C3,2,3)"),
            _cell("Tablo", "H11", 11, "H", None, formula="INDEX(A1:C3,5,1)"),
            _cell("Tablo", "H12", 12, "H", None, formula='INDEX(C1:C3,MATCH("KOD2",A1:A3,0))'),
            _cell("Tablo", "H13", 13, "H", None, formula="SUM(INDEX(A1:C3,0,2))"),
            _cell("Tablo", "H14", 14, "H", None, formula="INDEX(A1:C1,2)"),
            _cell("Tablo", "H15", 15, "H", None, formula="MATCH(500,G1:G3,-1)"),
        ],
    )
    res = evaluate_workbook(Workbook(path="lookup.xlsx", sheets=[s]))

    assert res.get("Tablo!H1") == "Iki"
    assert res.get("Tablo!H2") == "#N/A"
    assert res.get("Tablo!H3") == "#REF!"
    assert res.get("Tablo!H4") == "Orta"
    assert res.get("Tablo!H5") == 10
    assert res.get("Tablo!H6") == 3
    assert res.get("Tablo!H7") == 2
    assert res.get("Tablo!H8") == 2
    assert res.get("Tablo!H9") == -1
    assert res.get("Tablo!H10") == "Iki"
    assert res.get("Tablo!H11") == "#REF!"
    assert res.get("Tablo!H12") == "Iki"
    assert res.get("Tablo!H13") == 60
    assert res.get("Tablo!H14") == 10
    assert res.get("Tablo!H15") == "#N/A"
    assert res.errors["Tablo!H2"] == "#N/A"
    assert res.errors["Tablo!H3"] == "#REF!"
    assert res.errors["Tablo!H15"] == "#N/A"


def test_cross_sheet_defined_name_and_overrides() -> None:
    param = _make_sheet(
        "Parametreler",
        [
            _cell("Parametreler", "A1", 1, "A", "Kur"),
            _cell("Parametreler", "B1", 1, "B", 35),
        ],
        index=0,
    )
    satis = _make_sheet(
        "Satis Raporu",
        [
            _cell("Satis Raporu", "A1", 1, "A", 10),
            _cell("Satis Raporu", "B1", 1, "B", 20),
            _cell("Satis Raporu", "C1", 1, "C", 0, formula="A1*B1*Parametreler!B1"),
            _cell("Satis Raporu", "D1", 1, "D", 0, formula="C1*(1+KDV_ORANI)"),
            _cell("Satis Raporu", "E1", 1, "E", 0, formula="SUM(A:A)"),
        ],
        index=1,
    )
    wb = Workbook(
        path="cross.xlsx",
        sheets=[param, satis],
        defined_names=[DefinedName(name="KDV_ORANI", formula="0.2")],
    )

    res = evaluate_workbook(wb)
    assert res.get("'Satis Raporu'!C1") == 7000
    assert res.get("'Satis Raporu'!D1") == pytest.approx(8400.0)
    assert res.get("'Satis Raporu'!E1") == 10

    # Girdi hücrelerini override ile tekrar oynat (replay)
    replayed = evaluate_workbook(
        wb,
        overrides={
            "parametreler!$B$1": 40,
            "'Satis Raporu'!A1": 5,
        },
    )
    assert replayed.get("'Satis Raporu'!C1") == 4000
    assert replayed.get("'Satis Raporu'!D1") == pytest.approx(4800.0)
    assert replayed.get("'Satis Raporu'!E1") == 5
    # Topolojik sıra: C1, D1'den önce değerlendirilmeli
    assert replayed.evaluation_order.index(
        "'Satis Raporu'!C1"
    ) < replayed.evaluation_order.index("'Satis Raporu'!D1")


def test_circular_and_external_link_safe_fallback() -> None:
    s1 = _make_sheet(
        "Ana",
        [
            _cell("Ana", "A1", 1, "A", 123, formula="B1+1"),
            _cell("Ana", "B1", 1, "B", 122, formula="A1-1"),
            _cell("Ana", "C1", 1, "C", 245, formula="A1+B1"),
            _cell("Ana", "B9", 9, "B", 0, formula="C1*2"),
            _cell("Ana", "D1", 1, "D", 34.5, formula="[1]Kurlar!B2"),
            _cell("Ana", "E1", 1, "E", 0, formula="D1*10"),
        ],
    )
    wb = Workbook(
        path="fallback.xlsx",
        sheets=[s1],
        external_links=[ExternalLink(index=1, target="dis_kur.xlsx")],
    )

    res = evaluate_workbook(wb)
    assert res.fallbacks["Ana!A1"] == "circular_reference"
    assert res.fallbacks["Ana!B1"] == "circular_reference"
    assert res.fallbacks["Ana!D1"] == "external_link"
    assert res.get("Ana!A1") == 123
    assert res.get("Ana!B1") == 122
    assert res.get("Ana!C1") == 245
    assert res.get("Ana!B9") == 490
    assert res.get("Ana!D1") == 34.5
    assert res.get("Ana!E1") == pytest.approx(345.0)
    assert res.evaluation_order.index("Ana!C1") < res.evaluation_order.index("Ana!B9")


def test_sample_pricing_xlsx_end_to_end(tmp_path: Path) -> None:
    xlsx_path = create_sample_pricing_xlsx(tmp_path / "ornek_fiyat.xlsx")
    wb = load_xlsx(xlsx_path)

    res = evaluate_workbook(wb)
    assert res.get("Fiyatlandirma!E2") == 0
    assert res.get("Fiyatlandirma!F2") == 500
    assert res.get("Fiyatlandirma!E3") == 0.15
    assert res.get("Fiyatlandirma!F3") == pytest.approx(1020.0)
    assert res.get("Fiyatlandirma!F4") == pytest.approx(1350.0)
    assert res.get("Fiyatlandirma!F5") == pytest.approx(1200.0)
    assert res.fallbacks["Kur!B1"] == "external_link"
    assert res.get("Kur!B1") == 34.5

    # Adet değiştirildiğinde iskonto eşiği devreye girmeli
    replayed = evaluate_workbook(wb, overrides={"Fiyatlandirma!B2": 10})
    assert replayed.get("Fiyatlandirma!E2") == 0.15
    assert replayed.get("Fiyatlandirma!F2") == pytest.approx(850.0)

    # Gizli sayfa üzerinde de hesaplama kontrolü
    kur_sheet = wb.get_sheet("Kur")
    assert kur_sheet is not None
    assert kur_sheet.visibility == SheetVisibility.HIDDEN
    assert res.to_dict()["fallbacks"]["Kur!B1"] == "external_link"
