"""Excel formül AST ayrıştırıcı, normalleştirici ve koşullu zincir çıkarıcı birim testleri."""

from __future__ import annotations

import pytest

from tablo_otopsi.formula_parser import (
    AxisRangeNode,
    BinaryOpNode,
    BooleanNode,
    CellRefNode,
    ErrorNode,
    FormulaParseError,
    FuncCallNode,
    NameRefNode,
    NumberNode,
    RangeRefNode,
    StringNode,
    TokenType,
    UnaryOpNode,
    extract_conditional_chains,
    format_formula,
    normalize_formula_pattern,
    parse_formula,
    tokenize_formula,
)


def test_parse_literals_and_errors() -> None:
    assert parse_formula("=42") == NumberNode(value=42, raw="42")
    assert parse_formula("3.14") == NumberNode(value=3.14, raw="3.14")
    assert parse_formula(".5") == NumberNode(value=0.5, raw=".5")
    assert parse_formula("1.5e-3") == NumberNode(value=0.0015, raw="1.5e-3")
    assert parse_formula('="Merhaba ""Dunya"""') == StringNode(value='Merhaba "Dunya"')
    assert parse_formula("=true") == BooleanNode(value=True)
    assert parse_formula("=FALSE") == BooleanNode(value=False)
    assert parse_formula("=#DIV/0!") == ErrorNode(code="#DIV/0!")
    assert parse_formula("=#n/a") == ErrorNode(code="#N/A")
    assert parse_formula("=TRUE()") == FuncCallNode(name="TRUE", args=())


def test_arithmetic_concat_and_comparison_precedence() -> None:
    ast = parse_formula("=1+2*3")
    assert ast == BinaryOpNode(
        op="+",
        left=NumberNode(1, "1"),
        right=BinaryOpNode(op="*", left=NumberNode(2, "2"), right=NumberNode(3, "3")),
    )

    paren_ast = parse_formula("=(1+2)*3")
    assert paren_ast == BinaryOpNode(
        op="*",
        left=BinaryOpNode(op="+", left=NumberNode(1, "1"), right=NumberNode(2, "2")),
        right=NumberNode(3, "3"),
    )

    # Excel önceliği: tekli '-' üs alma '^' işleminden önce gelir ve '^' sol-ilişkilidir.
    neg_pow = parse_formula("=-2^2")
    assert neg_pow == BinaryOpNode(
        op="^",
        left=UnaryOpNode(op="-", operand=NumberNode(2, "2")),
        right=NumberNode(2, "2"),
    )
    chained_pow = parse_formula("=2^3^2")
    assert chained_pow == BinaryOpNode(
        op="^",
        left=BinaryOpNode(op="^", left=NumberNode(2, "2"), right=NumberNode(3, "3")),
        right=NumberNode(2, "2"),
    )

    # Percent ve çift tekli eksi (--A1)
    assert parse_formula("=10%") == UnaryOpNode(op="%", operand=NumberNode(10, "10"))
    assert parse_formula("=--A1") == UnaryOpNode(
        op="-",
        operand=UnaryOpNode(op="-", operand=CellRefNode(col="A", row=1)),
    )

    # Metin birleştirme karşılaştırmadan daha yüksek önceliklidir.
    cmp_concat = parse_formula('=A1&"-"&B1="X-Y"')
    assert isinstance(cmp_concat, BinaryOpNode)
    assert cmp_concat.op == "="
    assert isinstance(cmp_concat.left, BinaryOpNode)
    assert cmp_concat.left.op == "&"
    assert cmp_concat.right == StringNode("X-Y")

    for op in ("=", "<>", "<", "<=", ">", ">="):
        expr = parse_formula(f"=A1{op}B1")
        assert isinstance(expr, BinaryOpNode)
        assert expr.op == op


def test_cell_range_sheet_and_external_book_references() -> None:
    rel_cell = parse_formula("=a1")
    assert rel_cell == CellRefNode(col="A", row=1, col_abs=False, row_abs=False)

    abs_cell = parse_formula("=$A$1")
    assert abs_cell == CellRefNode(col="A", row=1, col_abs=True, row_abs=True)

    mixed_cell = parse_formula("=B$12")
    assert mixed_cell == CellRefNode(col="B", row=12, col_abs=False, row_abs=True)

    rng = parse_formula("=A1:C10")
    assert rng == RangeRefNode(
        start=CellRefNode(col="A", row=1),
        end=CellRefNode(col="C", row=10),
    )

    quoted_sheet = parse_formula("='Satis 2026'!B2")
    assert quoted_sheet == CellRefNode(col="B", row=2, sheet="Satis 2026")

    escaped_sheet = parse_formula("='Ali''nin Raporu'!$C$3:$D$8")
    assert escaped_sheet == RangeRefNode(
        start=CellRefNode(col="C", row=3, col_abs=True, row_abs=True, sheet="Ali'nin Raporu"),
        end=CellRefNode(col="D", row=8, col_abs=True, row_abs=True, sheet="Ali'nin Raporu"),
    )

    ext_ref = parse_formula("=[Kur.xlsx]USD!A1")
    assert ext_ref == CellRefNode(col="A", row=1, sheet="USD", external_book="Kur.xlsx")

    quoted_ext_rng = parse_formula("='[Kur Dosyasi.xlsx]Satis 2026'!$A$1:B5")
    assert quoted_ext_rng == RangeRefNode(
        start=CellRefNode(
            col="A",
            row=1,
            col_abs=True,
            row_abs=True,
            sheet="Satis 2026",
            external_book="Kur Dosyasi.xlsx",
        ),
        end=CellRefNode(
            col="B",
            row=5,
            col_abs=False,
            row_abs=False,
            sheet="Satis 2026",
            external_book="Kur Dosyasi.xlsx",
        ),
    )

    col_rng = parse_formula("=SUM($B:D)")
    assert col_rng == FuncCallNode(
        name="SUM",
        args=(AxisRangeNode(kind="col", start="B", end="D", start_abs=True, end_abs=False),),
    )

    row_rng = parse_formula("=SUM(1:$3)")
    assert row_rng == FuncCallNode(
        name="SUM",
        args=(AxisRangeNode(kind="row", start=1, end=3, start_abs=False, end_abs=True),),
    )

    named_ref = parse_formula("=A1*KDV_ORANI")
    assert named_ref == BinaryOpNode(
        op="*",
        left=CellRefNode(col="A", row=1),
        right=NameRefNode(name="KDV_ORANI"),
    )

    # Türkçe karakterli sayfa adı desteği
    tr_sheet = parse_formula("=Satış!A1")
    assert tr_sheet == CellRefNode(col="A", row=1, sheet="Satış")


def test_nested_excel_functions_parse_correctly() -> None:
    formula = (
        "=IFERROR("
        "IF(AND(B2>=10,OR(C2=\"VIP\",D2>500)),"
        "SUMIF('Satis 2026'!$A$2:$A$100,A2,'Satis 2026'!$D$2:$D$100)*0.15,"
        "INDEX([Kur.xlsx]USD!$B$2:$B$20,MATCH(A2,[Kur.xlsx]USD!$A$2:$A$20,0))),"
        "VLOOKUP(A2,$F$2:$H$50,3,FALSE))"
    )
    ast = parse_formula(formula)
    assert isinstance(ast, FuncCallNode)
    assert ast.name == "IFERROR"
    assert len(ast.args) == 2

    inner_if = ast.args[0]
    assert isinstance(inner_if, FuncCallNode)
    assert inner_if.name == "IF"
    assert len(inner_if.args) == 3

    and_call = inner_if.args[0]
    assert isinstance(and_call, FuncCallNode)
    assert and_call.name == "AND"
    assert isinstance(and_call.args[1], FuncCallNode)
    assert and_call.args[1].name == "OR"

    vlookup = ast.args[1]
    assert isinstance(vlookup, FuncCallNode)
    assert vlookup.name == "VLOOKUP"
    assert vlookup.args[3] == BooleanNode(False)

    # Çok koşullu IFS fonksiyonu
    ifs_ast = parse_formula('=ifs(A2>100,"A",A2>50,"B",TRUE,"C")')
    assert isinstance(ifs_ast, FuncCallNode)
    assert ifs_ast.name == "IFS"
    assert len(ifs_ast.args) == 6

    # Sıfır argümanlı fonksiyonlar ve noktalı fonksiyon adları
    assert parse_formula("=TODAY()") == FuncCallNode(name="TODAY", args=())
    stdev_ast = parse_formula("=STDEV.S(A1:A10)")
    assert isinstance(stdev_ast, FuncCallNode)
    assert stdev_ast.name == "STDEV.S"


def test_normalize_formula_pattern_matches_equivalent_rows() -> None:
    row2 = parse_formula("=IF(B2>=10, C2*$G$1, 0)")
    row5 = parse_formula("=if( b5 >= 10 , c5 * $G$1 , 0 )")
    row9_diff = parse_formula("=IF(B9>=10, C9*0.25, 0)")

    sig2 = normalize_formula_pattern(row2, row=2, col=5)
    sig5 = normalize_formula_pattern(row5, row=5, col=5)
    sig9 = normalize_formula_pattern(row9_diff, row=9, col=5)

    assert sig2 == "IF(R[0]C[-3]>=10,R[0]C[-2]*R1C7,0)"
    assert sig2 == sig5
    assert sig9 != sig2

    # Aralık ve sayfa/dış kitap normalleştirmesi
    sum2 = normalize_formula_pattern(parse_formula("=SUM('Satis 2026'!A2:C2)"), row=2, col=4)
    sum8 = normalize_formula_pattern(parse_formula("=SUM('Satis 2026'!A8:C8)"), row=8, col=4)
    assert sum2 == "SUM('Satis 2026'!R[0]C[-3]:R[0]C[-1])"
    assert sum2 == sum8

    ext2 = normalize_formula_pattern(parse_formula("=B2*[Kur.xlsx]USD!$B$1"), row=2, col=3)
    ext7 = normalize_formula_pattern(parse_formula("=B7*[Kur.xlsx]USD!$B$1"), row=7, col=3)
    assert ext2 == "R[0]C[-1]*[Kur.xlsx]USD!R1C2"
    assert ext2 == ext7

    # Tanımlı adlar büyük/küçük harf duyarsız normalize edilir
    n1 = normalize_formula_pattern(parse_formula("=a2*kdv_orani"), row=2, col=2)
    n2 = normalize_formula_pattern(parse_formula("=A5*KDV_ORANI"), row=5, col=2)
    assert n1 == n2 == "R[0]C[-1]*KDV_ORANI"

    # Parantez koruma
    assert normalize_formula_pattern(parse_formula("=(A2+B2)*C2"), row=2, col=4) == (
        "(R[0]C[-3]+R[0]C[-2])*R[0]C[-1]"
    )
    assert normalize_formula_pattern(parse_formula("=A2-(B2-C2)"), row=2, col=4) == (
        "R[0]C[-3]-(R[0]C[-2]-R[0]C[-1])"
    )

    with pytest.raises(ValueError):
        normalize_formula_pattern(row2, row=0, col=1)


def test_format_formula_roundtrip() -> None:
    formula = "IF(B2>=10,'Satis 2026'!C2*(1+0.18),[Kur.xlsx]USD!$B$1)"
    ast = parse_formula(formula)
    formatted = format_formula(ast)
    assert formatted == formula
    assert parse_formula(formatted) == ast


def test_extract_conditional_chains_nested_if_and_thresholds() -> None:
    ast = parse_formula(
        '=IFERROR(IF(AND(B2>=10,C2="VIP"),0.2,IF(100<=D2,0.1,IF(E2>-5,0.05,0))),0)'
    )
    chain = extract_conditional_chains(ast)

    assert chain.max_depth == 4
    assert chain.branch_count == 4
    assert chain.functions == ("IFERROR", "IF")
    assert len(chain.conditions) == 4

    threshold_pairs = [(t.operator, t.value, t.kind) for t in chain.thresholds]
    assert (">=", 10, "number") in threshold_pairs
    assert ("=", "VIP", "string") in threshold_pairs
    # '100<=D2' ifadesi normalize edilerek '>=' 100 olarak çıkarılmalı
    assert (">=", 100, "number") in threshold_pairs
    assert (">", -5, "number") in threshold_pairs

    chain_dict = chain.to_dict()
    assert chain_dict["max_depth"] == 4
    assert chain_dict["branch_count"] == 4


def test_extract_conditional_chains_ifs_switch_and_non_conditional() -> None:
    ifs_chain = extract_conditional_chains(
        parse_formula('=IFS(A2>=1000,"Altin",A2>=500,"Gumus",TRUE,"Standart")')
    )
    assert ifs_chain.max_depth == 1
    assert ifs_chain.branch_count == 3
    assert ifs_chain.functions == ("IFS",)
    assert [(t.operator, t.value) for t in ifs_chain.thresholds] == [
        (">=", 1000),
        (">=", 500),
    ]

    switch_chain = extract_conditional_chains(
        parse_formula('=SWITCH(A2,"TR",0.2,"DE",0.19,0)')
    )
    assert switch_chain.max_depth == 1
    assert switch_chain.branch_count == 2
    assert switch_chain.functions == ("SWITCH",)
    assert [(t.operator, t.value, t.kind) for t in switch_chain.thresholds] == [
        ("=", "TR", "string"),
        ("=", "DE", "string"),
    ]

    plain_chain = extract_conditional_chains(parse_formula("=SUM(A1:A10)*1.2"))
    assert plain_chain.max_depth == 0
    assert plain_chain.branch_count == 0
    assert plain_chain.functions == ()
    assert plain_chain.thresholds == ()


def test_tokenize_formula_produces_expected_tokens() -> None:
    tokens = tokenize_formula("=IF(A1>=10%,1,0)")
    assert [t.type for t in tokens] == [
        TokenType.IDENT,
        TokenType.LPAREN,
        TokenType.CELL_REF,
        TokenType.OP,
        TokenType.NUMBER,
        TokenType.PERCENT,
        TokenType.COMMA,
        TokenType.NUMBER,
        TokenType.COMMA,
        TokenType.NUMBER,
        TokenType.RPAREN,
        TokenType.EOF,
    ]


@pytest.mark.parametrize(
    "bad_formula",
    [
        "",
        "   ",
        "=",
        "=A1+",
        "=*A1",
        "=(A1+B1",
        "=A1+B1)",
        "=SUM(A1,)",
        "=IF(A1>0,,1)",
        "=IF(A1>0,1",
        "=A1 B1",
        '="kapanmamis',
        "='Satis 2026!A1",
        "='Satis 2026'A1",
        "=''!A1",
        "=[Kur.xlsxUSD!A1",
        "=[]USD!A1",
        "=[Kur.xlsx]USD",
        "=Sayfa1!",
        "=A1:",
        "=#BILINMEYEN!",
        "=SUM(A1;B1)",
        "=1.2.3",
        "=1e+",
        "=$",
        "=Sayfa1!SUM(A1)",
    ],
)
def test_invalid_formulas_raise_formula_parse_error(bad_formula: str) -> None:
    with pytest.raises(FormulaParseError):
        parse_formula(bad_formula)
