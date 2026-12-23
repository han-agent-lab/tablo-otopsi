"""Excel formül sözcükleyicisi (lexer), AST ayrıştırıcısı ve örüntü normalleştiricisi."""

from __future__ import annotations

import re
from dataclasses import dataclass
from enum import StrEnum
from typing import Any

from tablo_otopsi.models import column_letter_to_index

_MAX_EXCEL_COL = 16384
_MAX_EXCEL_ROW = 1048576

_ERROR_CODES = frozenset(
    {
        "#DIV/0!",
        "#VALUE!",
        "#REF!",
        "#NAME?",
        "#NUM!",
        "#NULL!",
        "#N/A",
        "#SPILL!",
        "#CALC!",
    }
)

_COMPARISON_OPS = frozenset({"=", "<>", "<", "<=", ">", ">="})
_FLIPPED_COMPARISON_OPS: dict[str, str] = {
    "=": "=",
    "<>": "<>",
    "<": ">",
    "<=": ">=",
    ">": "<",
    ">=": "<=",
}

_BINARY_PRECEDENCE: dict[str, int] = {
    "=": 1,
    "<>": 1,
    "<": 1,
    "<=": 1,
    ">": 1,
    ">=": 1,
    "&": 2,
    "+": 3,
    "-": 3,
    "*": 4,
    "/": 4,
    "^": 5,
}

_NON_ASSOC_RIGHT_OPS = frozenset({"-", "/", "^", "=", "<>", "<", "<=", ">", ">="})
_CONDITIONAL_FUNCTIONS = frozenset({"IF", "IFS", "IFERROR", "IFNA", "SWITCH"})
_LOGICAL_FUNCTIONS = frozenset({"AND", "OR", "NOT", "XOR"})
_SHEET_QUOTE_CHARS = frozenset({" ", "!", "'", "-", "+", "(", ")", "[", "]", ",", ";", "&", "="})

_CELL_REF_RE = re.compile(
    r"^(?P<col_abs>\$?)(?P<col>[A-Za-z]{1,3})(?P<row_abs>\$?)(?P<row>[1-9]\d{0,6})$"
)
_COL_ONLY_RE = re.compile(r"^(?P<abs>\$?)(?P<col>[A-Za-z]{1,3})$")
_ROW_ONLY_RE = re.compile(r"^(?P<abs>\$?)(?P<row>[1-9]\d{0,6})$")
_ERROR_TOKEN_RE = re.compile(
    r"#(?:DIV/0!|VALUE!|REF!|NAME\?|NUM!|NULL!|N/A|SPILL!|CALC!)",
    re.IGNORECASE,
)


class FormulaParseError(Exception):
    """Excel formülü sözcükleme veya ayrıştırma sırasında fırlatılan hata."""

    def __init__(
        self,
        message: str,
        formula: str | None = None,
        position: int | None = None,
    ) -> None:
        self.formula = formula
        self.position = position
        if position is not None and formula is not None:
            full_message = f"{message} (konum={position}, formül={formula!r})"
        elif formula is not None:
            full_message = f"{message} (formül={formula!r})"
        else:
            full_message = message
        super().__init__(full_message)


class TokenType(StrEnum):
    """Formül sözcükleyicisinin ürettiği jeton türleri."""

    NUMBER = "NUMBER"
    STRING = "STRING"
    BOOLEAN = "BOOLEAN"
    ERROR = "ERROR"
    CELL_REF = "CELL_REF"
    ABS_COL = "ABS_COL"
    ABS_ROW = "ABS_ROW"
    SHEET_PREFIX = "SHEET_PREFIX"
    IDENT = "IDENT"
    OP = "OP"
    COLON = "COLON"
    COMMA = "COMMA"
    PERCENT = "PERCENT"
    LPAREN = "LPAREN"
    RPAREN = "RPAREN"
    EOF = "EOF"


@dataclass(frozen=True, slots=True)
class Token:
    """Tek bir sözcük birimi (token)."""

    type: TokenType
    value: str
    position: int


@dataclass(frozen=True, slots=True)
class NumberNode:
    """Sayısal sabit AST düğümü."""

    value: int | float
    raw: str | None = None


@dataclass(frozen=True, slots=True)
class StringNode:
    """Metin sabiti AST düğümü."""

    value: str


@dataclass(frozen=True, slots=True)
class BooleanNode:
    """Mantıksal sabit (TRUE/FALSE) AST düğümü."""

    value: bool


@dataclass(frozen=True, slots=True)
class ErrorNode:
    """Excel hata sabiti AST düğümü (#DIV/0!, #N/A vb.)."""

    code: str


@dataclass(frozen=True, slots=True)
class CellRefNode:
    """Tekil hücre başvurusu AST düğümü (örn. A1, $B$2, 'Satis 2026'!C3)."""

    col: str
    row: int
    col_abs: bool = False
    row_abs: bool = False
    sheet: str | None = None
    external_book: str | None = None

    @property
    def col_index(self) -> int:
        """Sütunun 1 tabanlı sayısal indeksini döndürür."""
        return column_letter_to_index(self.col)


@dataclass(frozen=True, slots=True)
class RangeRefNode:
    """İki hücre arasındaki aralık başvurusu AST düğümü (örn. A1:C10)."""

    start: CellRefNode
    end: CellRefNode


@dataclass(frozen=True, slots=True)
class AxisRangeNode:
    """Tam sütun (A:C) veya tam satır (1:10) aralığı AST düğümü."""

    kind: str  # "col" veya "row"
    start: str | int
    end: str | int
    start_abs: bool = False
    end_abs: bool = False
    sheet: str | None = None
    external_book: str | None = None


@dataclass(frozen=True, slots=True)
class NameRefNode:
    """Tanımlı ad başvurusu AST düğümü (örn. KDV_ORANI)."""

    name: str
    sheet: str | None = None
    external_book: str | None = None


@dataclass(frozen=True, slots=True)
class UnaryOpNode:
    """Tekli işlem AST düğümü ('+', '-' ön ek veya '%' son ek)."""

    op: str
    operand: FormulaNode


@dataclass(frozen=True, slots=True)
class BinaryOpNode:
    """İkili işlem AST düğümü (+, -, *, /, ^, &, =, <>, <, <=, >, >=)."""

    op: str
    left: FormulaNode
    right: FormulaNode


@dataclass(frozen=True, slots=True)
class FuncCallNode:
    """Fonksiyon çağrısı AST düğümü (örn. IF(...), SUM(...))."""

    name: str
    args: tuple[FormulaNode, ...]


FormulaNode = (
    NumberNode
    | StringNode
    | BooleanNode
    | ErrorNode
    | CellRefNode
    | RangeRefNode
    | AxisRangeNode
    | NameRefNode
    | UnaryOpNode
    | BinaryOpNode
    | FuncCallNode
)


@dataclass(frozen=True, slots=True)
class ThresholdValue:
    """Koşul ifadesinden çıkarılan karşılaştırma eşik değeri."""

    operator: str
    value: int | float | str | bool
    kind: str  # "number", "string", "boolean"
    expression: str

    def to_dict(self) -> dict[str, Any]:
        return {
            "operator": self.operator,
            "value": self.value,
            "kind": self.kind,
            "expression": self.expression,
        }


@dataclass(frozen=True, slots=True)
class ConditionalBranch:
    """Koşullu formül içindeki tek bir karar dalı."""

    function: str
    condition: FormulaNode
    condition_text: str
    depth: int
    thresholds: tuple[ThresholdValue, ...] = ()
    true_branch: FormulaNode | None = None
    false_branch: FormulaNode | None = None

    def to_dict(self) -> dict[str, Any]:
        return {
            "function": self.function,
            "condition": self.condition_text,
            "depth": self.depth,
            "thresholds": [t.to_dict() for t in self.thresholds],
            "true_branch": format_formula(self.true_branch)
            if self.true_branch is not None
            else None,
            "false_branch": format_formula(self.false_branch)
            if self.false_branch is not None
            else None,
        }


@dataclass(frozen=True, slots=True)
class ConditionalChain:
    """Bir formül AST'sinden çıkarılan koşullu dallanma ve eşik özeti."""

    max_depth: int
    branch_count: int
    functions: tuple[str, ...]
    conditions: tuple[str, ...]
    thresholds: tuple[ThresholdValue, ...]
    branches: tuple[ConditionalBranch, ...]

    def to_dict(self) -> dict[str, Any]:
        return {
            "max_depth": self.max_depth,
            "branch_count": self.branch_count,
            "functions": list(self.functions),
            "conditions": list(self.conditions),
            "thresholds": [t.to_dict() for t in self.thresholds],
            "branches": [b.to_dict() for b in self.branches],
        }


def _strip_leading_equals(formula: str) -> tuple[str, int]:
    """Formül başındaki boşlukları ve varsa tek '=' işaretini kaldırır."""
    idx = 0
    length = len(formula)
    while idx < length and formula[idx].isspace():
        idx += 1
    if idx < length and formula[idx] == "=":
        idx += 1
    return formula, idx


def _is_valid_col_letters(letters: str) -> bool:
    if not letters or len(letters) > 3 or not letters.isascii() or not letters.isalpha():
        return False
    return 1 <= column_letter_to_index(letters) <= _MAX_EXCEL_COL


def _is_valid_cell_ref(text: str) -> bool:
    match = _CELL_REF_RE.match(text)
    if not match:
        return False
    col_letters = match.group("col")
    row_num = int(match.group("row"))
    return _is_valid_col_letters(col_letters) and 1 <= row_num <= _MAX_EXCEL_ROW


def _is_ident_start(ch: str) -> bool:
    return ch.isalpha() or ch == "_"


def _is_ident_char(ch: str) -> bool:
    return ch.isalnum() or ch in {"_", "."}


def _read_quoted_sheet_prefix(text: str, start: int) -> tuple[str, int]:
    length = len(text)
    i = start + 1
    while i < length:
        if text[i] == "'":
            if i + 1 < length and text[i + 1] == "'":
                i += 2
                continue
            end_quote = i + 1
            if end_quote >= length or text[end_quote] != "!":
                raise FormulaParseError(
                    "Tırnaklı sayfa adından sonra '!' bekleniyor.",
                    formula=text,
                    position=end_quote,
                )
            inner = text[start + 1 : i]
            if not inner:
                raise FormulaParseError(
                    "Boş sayfa adı kullanılamaz.",
                    formula=text,
                    position=start,
                )
            return text[start:end_quote], end_quote + 1
        i += 1
    raise FormulaParseError(
        "Kapatılmamış sayfa adı tırnağı (').",
        formula=text,
        position=start,
    )


def _read_external_sheet_prefix(text: str, start: int) -> tuple[str, int]:
    length = len(text)
    close_bracket = text.find("]", start + 1)
    if close_bracket == -1:
        raise FormulaParseError(
            "Kapatılmamış dış çalışma kitabı ayracı (']' eksik).",
            formula=text,
            position=start,
        )
    book_name = text[start + 1 : close_bracket]
    if not book_name:
        raise FormulaParseError(
            "Dış çalışma kitabı adı boş olamaz.",
            formula=text,
            position=start,
        )
    i = close_bracket + 1
    while i < length and _is_ident_char(text[i]):
        i += 1
    if i < length and text[i] == ":":
        j = i + 1
        while j < length and _is_ident_char(text[j]):
            j += 1
        if j < length and text[j] == "!":
            i = j
    if i >= length or text[i] != "!":
        raise FormulaParseError(
            "Dış çalışma kitabı başvurusundan sonra '!' bekleniyor.",
            formula=text,
            position=i,
        )
    return text[start:i], i + 1


def _read_number(text: str, start: int) -> tuple[str, int]:
    length = len(text)
    i = start
    has_dot = False
    while i < length and (text[i].isdigit() or text[i] == "."):
        if text[i] == ".":
            if has_dot:
                raise FormulaParseError(
                    "Geçersiz sayısal sabit: birden fazla ondalık nokta.",
                    formula=text,
                    position=i,
                )
            has_dot = True
        i += 1
    if i < length and text[i] in {"e", "E"}:
        exp_pos = i
        i += 1
        if i < length and text[i] in {"+", "-"}:
            i += 1
        exp_digits_start = i
        while i < length and text[i].isdigit():
            i += 1
        if i == exp_digits_start:
            raise FormulaParseError(
                "Geçersiz bilimsel gösterim: üs basamakları eksik.",
                formula=text,
                position=exp_pos,
            )
    if i < length and _is_ident_start(text[i]):
        raise FormulaParseError(
            f"Geçersiz sayısal ifade veya tanımlayıcı: {text[start : i + 1]!r}.",
            formula=text,
            position=i,
        )
    return text[start:i], i


def _read_string(text: str, start: int) -> tuple[str, int]:
    length = len(text)
    i = start + 1
    chars: list[str] = []
    while i < length:
        ch = text[i]
        if ch == '"':
            if i + 1 < length and text[i + 1] == '"':
                chars.append('"')
                i += 2
                continue
            return "".join(chars), i + 1
        chars.append(ch)
        i += 1
    raise FormulaParseError(
        "Kapatılmamış metin sabiti (\").",
        formula=text,
        position=start,
    )


def _read_dollar_ref(text: str, start: int) -> tuple[Token, int]:
    length = len(text)
    i = start + 1
    if i >= length:
        raise FormulaParseError(
            "'$' karakterinden sonra sütun veya satır bekleniyor.",
            formula=text,
            position=start,
        )
    if text[i].isascii() and text[i].isalpha():
        col_start = i
        while i < length and text[i].isascii() and text[i].isalpha():
            i += 1
        col_part = text[col_start:i]
        if not _is_valid_col_letters(col_part):
            raise FormulaParseError(
                f"Geçersiz mutlak sütun başvurusu: {text[start:i]!r}.",
                formula=text,
                position=start,
            )
        if i < length and text[i] == "$":
            row_start = i + 1
            j = row_start
            while j < length and text[j].isdigit():
                j += 1
            if j == row_start:
                raise FormulaParseError(
                    "Geçersiz mutlak hücre başvurusu: satır numarası eksik.",
                    formula=text,
                    position=i,
                )
            ref_text = text[start:j]
            if j < length and _is_ident_char(text[j]):
                raise FormulaParseError(
                    f"Geçersiz hücre başvurusu: {text[start : j + 1]!r}.",
                    formula=text,
                    position=start,
                )
            if not _is_valid_cell_ref(ref_text):
                raise FormulaParseError(
                    f"Hücre başvurusu Excel sınırları dışında: {ref_text!r}.",
                    formula=text,
                    position=start,
                )
            return Token(TokenType.CELL_REF, ref_text, start), j
        if i < length and text[i].isdigit():
            row_start = i
            while i < length and text[i].isdigit():
                i += 1
            ref_text = text[start:i]
            if i < length and _is_ident_char(text[i]):
                raise FormulaParseError(
                    f"Geçersiz hücre başvurusu: {text[start : i + 1]!r}.",
                    formula=text,
                    position=start,
                )
            if not _is_valid_cell_ref(ref_text):
                raise FormulaParseError(
                    f"Hücre başvurusu Excel sınırları dışında: {ref_text!r}.",
                    formula=text,
                    position=start,
                )
            return Token(TokenType.CELL_REF, ref_text, start), i
        return Token(TokenType.ABS_COL, text[start:i], start), i

    if text[i].isdigit():
        row_start = i
        while i < length and text[i].isdigit():
            i += 1
        row_text = text[row_start:i]
        row_num = int(row_text)
        if row_num < 1 or row_num > _MAX_EXCEL_ROW:
            raise FormulaParseError(
                f"Mutlak satır başvurusu Excel sınırları dışında: {text[start:i]!r}.",
                formula=text,
                position=start,
            )
        if i < length and _is_ident_char(text[i]):
            raise FormulaParseError(
                f"Geçersiz mutlak satır başvurusu: {text[start : i + 1]!r}.",
                formula=text,
                position=start,
            )
        return Token(TokenType.ABS_ROW, text[start:i], start), i

    raise FormulaParseError(
        f"Geçersiz '$' kullanımı: {text[start : start + 2]!r}.",
        formula=text,
        position=start,
    )


def tokenize_formula(formula: str) -> list[Token]:
    """Excel formül metnini sözcük birimlerine (Token listesi) ayırır."""
    if not isinstance(formula, str):
        raise FormulaParseError("Formül metin (str) tipinde olmalıdır.")
    text, i = _strip_leading_equals(formula)
    length = len(text)
    tokens: list[Token] = []

    while i < length:
        ch = text[i]
        if ch.isspace():
            i += 1
            continue

        if ch == '"':
            value, next_i = _read_string(text, i)
            tokens.append(Token(TokenType.STRING, value, i))
            i = next_i
            continue

        if ch == "'":
            prefix, next_i = _read_quoted_sheet_prefix(text, i)
            tokens.append(Token(TokenType.SHEET_PREFIX, prefix, i))
            i = next_i
            continue

        if ch == "[":
            prefix, next_i = _read_external_sheet_prefix(text, i)
            tokens.append(Token(TokenType.SHEET_PREFIX, prefix, i))
            i = next_i
            continue

        if ch == "#":
            err_match = _ERROR_TOKEN_RE.match(text, i)
            if not err_match:
                raise FormulaParseError(
                    f"Tanınmayan Excel hata sabiti: {text[i : i + 10]!r}.",
                    formula=text,
                    position=i,
                )
            code = err_match.group(0).upper()
            if code not in _ERROR_CODES:
                raise FormulaParseError(
                    f"Desteklenmeyen Excel hata kodu: {code!r}.",
                    formula=text,
                    position=i,
                )
            tokens.append(Token(TokenType.ERROR, code, i))
            i = err_match.end()
            continue

        if ch.isdigit() or (ch == "." and i + 1 < length and text[i + 1].isdigit()):
            num_text, next_i = _read_number(text, i)
            tokens.append(Token(TokenType.NUMBER, num_text, i))
            i = next_i
            continue

        if ch == "$":
            tok, next_i = _read_dollar_ref(text, i)
            tokens.append(tok)
            i = next_i
            continue

        if _is_ident_start(ch):
            start = i
            while i < length and _is_ident_char(text[i]):
                i += 1
            word = text[start:i]

            if i < length and text[i] == "!":
                tokens.append(Token(TokenType.SHEET_PREFIX, word, start))
                i += 1
                continue

            if i < length and text[i] == ":":
                j = i + 1
                while j < length and _is_ident_char(text[j]):
                    j += 1
                if j > i + 1 and j < length and text[j] == "!":
                    tokens.append(Token(TokenType.SHEET_PREFIX, text[start:j], start))
                    i = j + 1
                    continue

            if i < length and text[i] == "$" and _is_valid_col_letters(word):
                row_start = i + 1
                j = row_start
                while j < length and text[j].isdigit():
                    j += 1
                if j > row_start:
                    ref_text = text[start:j]
                    if j < length and _is_ident_char(text[j]):
                        raise FormulaParseError(
                            f"Geçersiz hücre başvurusu: {text[start : j + 1]!r}.",
                            formula=text,
                            position=start,
                        )
                    if not _is_valid_cell_ref(ref_text):
                        raise FormulaParseError(
                            f"Hücre başvurusu Excel sınırları dışında: {ref_text!r}.",
                            formula=text,
                            position=start,
                        )
                    tokens.append(Token(TokenType.CELL_REF, ref_text, start))
                    i = j
                    continue

            upper_word = word.upper()
            if upper_word in {"TRUE", "FALSE"}:
                tokens.append(Token(TokenType.BOOLEAN, upper_word, start))
            elif _is_valid_cell_ref(word):
                tokens.append(Token(TokenType.CELL_REF, word, start))
            else:
                tokens.append(Token(TokenType.IDENT, word, start))
            continue

        two_char = text[i : i + 2]
        if two_char in {"<=", ">=", "<>"}:
            tokens.append(Token(TokenType.OP, two_char, i))
            i += 2
            continue

        if ch in {"+", "-", "*", "/", "^", "&", "=", "<", ">"}:
            tokens.append(Token(TokenType.OP, ch, i))
            i += 1
            continue

        if ch == ":":
            tokens.append(Token(TokenType.COLON, ch, i))
            i += 1
            continue
        if ch == ",":
            tokens.append(Token(TokenType.COMMA, ch, i))
            i += 1
            continue
        if ch == "%":
            tokens.append(Token(TokenType.PERCENT, ch, i))
            i += 1
            continue
        if ch == "(":
            tokens.append(Token(TokenType.LPAREN, ch, i))
            i += 1
            continue
        if ch == ")":
            tokens.append(Token(TokenType.RPAREN, ch, i))
            i += 1
            continue

        raise FormulaParseError(
            f"Beklenmeyen karakter: {ch!r}.",
            formula=text,
            position=i,
        )

    if not tokens:
        raise FormulaParseError("Boş formül ayrıştırılamaz.", formula=text, position=i)

    tokens.append(Token(TokenType.EOF, "", length))
    return tokens


def _parse_sheet_prefix(
    raw_prefix: str,
    formula: str,
    position: int,
) -> tuple[str | None, str | None]:
    """Ham SHEET_PREFIX metnini (external_book, sheet) çiftine ayrıştırır."""
    if raw_prefix.startswith("'") and raw_prefix.endswith("'"):
        inner = raw_prefix[1:-1].replace("''", "'")
        if inner.startswith("["):
            close_idx = inner.find("]")
            if close_idx == -1:
                raise FormulaParseError(
                    f"Geçersiz dış kitap sayfa öneki: {raw_prefix!r}.",
                    formula=formula,
                    position=position,
                )
            book = inner[1:close_idx]
            sheet = inner[close_idx + 1 :] or None
            if not book:
                raise FormulaParseError(
                    f"Dış çalışma kitabı adı boş olamaz: {raw_prefix!r}.",
                    formula=formula,
                    position=position,
                )
            return book, sheet
        return None, inner

    if raw_prefix.startswith("["):
        close_idx = raw_prefix.find("]")
        if close_idx == -1:
            raise FormulaParseError(
                f"Geçersiz dış kitap sayfa öneki: {raw_prefix!r}.",
                formula=formula,
                position=position,
            )
        book = raw_prefix[1:close_idx]
        sheet = raw_prefix[close_idx + 1 :] or None
        return book, sheet

    return None, raw_prefix


def _parse_number_literal(raw: str) -> int | float:
    if "." not in raw and "e" not in raw and "E" not in raw:
        return int(raw)
    return float(raw)


def _is_plain_row_number(tok: Token) -> bool:
    if tok.type != TokenType.NUMBER or not tok.value.isdigit():
        return False
    val = int(tok.value)
    return 1 <= val <= _MAX_EXCEL_ROW


def _build_cell_ref_node(
    raw: str,
    sheet: str | None,
    external_book: str | None,
    formula: str,
    position: int,
) -> CellRefNode:
    match = _CELL_REF_RE.match(raw)
    if not match:
        raise FormulaParseError(
            f"Geçersiz hücre başvurusu: {raw!r}.",
            formula=formula,
            position=position,
        )
    col_abs = bool(match.group("col_abs"))
    col_letter = match.group("col").upper()
    row_abs = bool(match.group("row_abs"))
    row_num = int(match.group("row"))
    if not _is_valid_col_letters(col_letter) or row_num < 1 or row_num > _MAX_EXCEL_ROW:
        raise FormulaParseError(
            f"Hücre başvurusu Excel sınırları dışında: {raw!r}.",
            formula=formula,
            position=position,
        )
    return CellRefNode(
        col=col_letter,
        row=row_num,
        col_abs=col_abs,
        row_abs=row_abs,
        sheet=sheet,
        external_book=external_book,
    )


class _FormulaParser:
    """Özyinelemeli iniş (recursive-descent) Excel formül ayrıştırıcısı."""

    def __init__(self, tokens: list[Token], formula: str) -> None:
        self._tokens = tokens
        self._formula = formula
        self._pos = 0

    def _current(self) -> Token:
        return self._tokens[self._pos]

    def _peek(self, offset: int = 1) -> Token:
        idx = self._pos + offset
        if idx >= len(self._tokens):
            return self._tokens[-1]
        return self._tokens[idx]

    def _advance(self) -> Token:
        tok = self._tokens[self._pos]
        if self._pos < len(self._tokens) - 1:
            self._pos += 1
        return tok

    def _match_op(self, ops: set[str] | frozenset[str]) -> Token | None:
        tok = self._current()
        if tok.type == TokenType.OP and tok.value in ops:
            return self._advance()
        return None

    def parse(self) -> FormulaNode:
        node = self._parse_comparison()
        tok = self._current()
        if tok.type != TokenType.EOF:
            raise FormulaParseError(
                f"Formül sonunda beklenmeyen ifade: {tok.value!r}.",
                formula=self._formula,
                position=tok.position,
            )
        return node

    def _parse_comparison(self) -> FormulaNode:
        node = self._parse_concat()
        while True:
            op_tok = self._match_op(_COMPARISON_OPS)
            if op_tok is None:
                break
            right = self._parse_concat()
            node = BinaryOpNode(op=op_tok.value, left=node, right=right)
        return node

    def _parse_concat(self) -> FormulaNode:
        node = self._parse_additive()
        while True:
            op_tok = self._match_op({"&"})
            if op_tok is None:
                break
            right = self._parse_additive()
            node = BinaryOpNode(op=op_tok.value, left=node, right=right)
        return node

    def _parse_additive(self) -> FormulaNode:
        node = self._parse_multiplicative()
        while True:
            op_tok = self._match_op({"+", "-"})
            if op_tok is None:
                break
            right = self._parse_multiplicative()
            node = BinaryOpNode(op=op_tok.value, left=node, right=right)
        return node

    def _parse_multiplicative(self) -> FormulaNode:
        node = self._parse_power()
        while True:
            op_tok = self._match_op({"*", "/"})
            if op_tok is None:
                break
            right = self._parse_power()
            node = BinaryOpNode(op=op_tok.value, left=node, right=right)
        return node

    def _parse_power(self) -> FormulaNode:
        # Excel'de '^' sol-ilişkili (left-associative) ve tekli '-' üstten daha önceliklidir.
        node = self._parse_unary()
        while True:
            op_tok = self._match_op({"^"})
            if op_tok is None:
                break
            right = self._parse_unary()
            node = BinaryOpNode(op=op_tok.value, left=node, right=right)
        return node

    def _parse_unary(self) -> FormulaNode:
        op_tok = self._match_op({"+", "-"})
        if op_tok is not None:
            operand = self._parse_unary()
            return UnaryOpNode(op=op_tok.value, operand=operand)
        return self._parse_postfix()

    def _parse_postfix(self) -> FormulaNode:
        node = self._parse_primary()
        while self._current().type == TokenType.PERCENT:
            self._advance()
            node = UnaryOpNode(op="%", operand=node)
        return node

    def _parse_primary(self) -> FormulaNode:
        tok = self._current()

        if tok.type == TokenType.LPAREN:
            self._advance()
            inner = self._parse_comparison()
            closing = self._current()
            if closing.type != TokenType.RPAREN:
                raise FormulaParseError(
                    "Kapatılmamış parantez: ')' bekleniyor.",
                    formula=self._formula,
                    position=closing.position,
                )
            self._advance()
            return inner

        if tok.type == TokenType.SHEET_PREFIX:
            return self._parse_prefixed_reference()

        if tok.type == TokenType.CELL_REF:
            if self._peek().type == TokenType.LPAREN:
                return self._parse_func_call()
            return self._parse_cell_or_range(sheet=None, external_book=None)

        if tok.type == TokenType.ABS_COL:
            return self._parse_col_range(sheet=None, external_book=None)

        if tok.type == TokenType.ABS_ROW:
            return self._parse_row_range(sheet=None, external_book=None)

        if tok.type == TokenType.BOOLEAN:
            if self._peek().type == TokenType.LPAREN:
                return self._parse_func_call()
            self._advance()
            return BooleanNode(value=(tok.value == "TRUE"))

        if tok.type == TokenType.IDENT:
            next_tok = self._peek()
            if next_tok.type == TokenType.LPAREN:
                return self._parse_func_call()
            if next_tok.type == TokenType.COLON and _is_valid_col_letters(tok.value):
                return self._parse_col_range(sheet=None, external_book=None)
            self._advance()
            return NameRefNode(name=tok.value)

        if tok.type == TokenType.NUMBER:
            if _is_plain_row_number(tok) and self._peek().type == TokenType.COLON:
                return self._parse_row_range(sheet=None, external_book=None)
            self._advance()
            return NumberNode(value=_parse_number_literal(tok.value), raw=tok.value)

        if tok.type == TokenType.STRING:
            self._advance()
            return StringNode(value=tok.value)

        if tok.type == TokenType.ERROR:
            self._advance()
            return ErrorNode(code=tok.value)

        if tok.type == TokenType.EOF:
            raise FormulaParseError(
                "Beklenmeyen formül sonu: bir ifade bekleniyor.",
                formula=self._formula,
                position=tok.position,
            )

        raise FormulaParseError(
            f"Beklenmeyen jeton: {tok.value!r}.",
            formula=self._formula,
            position=tok.position,
        )

    def _parse_prefixed_reference(self) -> FormulaNode:
        prefix_tok = self._advance()
        external_book, sheet = _parse_sheet_prefix(
            prefix_tok.value, self._formula, prefix_tok.position
        )
        tok = self._current()

        if tok.type == TokenType.CELL_REF:
            return self._parse_cell_or_range(sheet=sheet, external_book=external_book)

        if tok.type == TokenType.ABS_COL:
            return self._parse_col_range(sheet=sheet, external_book=external_book)

        if tok.type == TokenType.ABS_ROW:
            return self._parse_row_range(sheet=sheet, external_book=external_book)

        if tok.type == TokenType.IDENT:
            if self._peek().type == TokenType.COLON and _is_valid_col_letters(tok.value):
                return self._parse_col_range(sheet=sheet, external_book=external_book)
            if self._peek().type == TokenType.LPAREN:
                raise FormulaParseError(
                    f"Sayfa önekinden sonra fonksiyon çağrısı kullanılamaz: {tok.value!r}.",
                    formula=self._formula,
                    position=tok.position,
                )
            self._advance()
            return NameRefNode(name=tok.value, sheet=sheet, external_book=external_book)

        if tok.type == TokenType.NUMBER and _is_plain_row_number(tok):
            if self._peek().type == TokenType.COLON:
                return self._parse_row_range(sheet=sheet, external_book=external_book)

        raise FormulaParseError(
            f"Sayfa önekinden ('{prefix_tok.value}!') sonra geçerli hücre/aralık bekleniyor.",
            formula=self._formula,
            position=tok.position,
        )

    def _parse_cell_or_range(
        self,
        sheet: str | None,
        external_book: str | None,
    ) -> CellRefNode | RangeRefNode:
        start_tok = self._advance()
        start_node = _build_cell_ref_node(
            start_tok.value, sheet, external_book, self._formula, start_tok.position
        )
        if self._current().type != TokenType.COLON:
            return start_node

        self._advance()
        end_sheet = sheet
        end_book = external_book
        if self._current().type == TokenType.SHEET_PREFIX:
            end_prefix = self._advance()
            end_book, end_sheet = _parse_sheet_prefix(
                end_prefix.value, self._formula, end_prefix.position
            )
        end_tok = self._current()
        if end_tok.type != TokenType.CELL_REF:
            raise FormulaParseError(
                "':' aralığından sonra geçerli bitiş hücre başvurusu bekleniyor.",
                formula=self._formula,
                position=end_tok.position,
            )
        self._advance()
        end_node = _build_cell_ref_node(
            end_tok.value, end_sheet, end_book, self._formula, end_tok.position
        )
        return RangeRefNode(start=start_node, end=end_node)

    def _parse_col_endpoint(self, tok: Token) -> tuple[str, bool]:
        if tok.type == TokenType.ABS_COL:
            match = _COL_ONLY_RE.match(tok.value)
            if not match or not _is_valid_col_letters(match.group("col")):
                raise FormulaParseError(
                    f"Geçersiz sütun aralığı ucu: {tok.value!r}.",
                    formula=self._formula,
                    position=tok.position,
                )
            return match.group("col").upper(), True
        if tok.type == TokenType.IDENT and _is_valid_col_letters(tok.value):
            return tok.value.upper(), False
        raise FormulaParseError(
            f"Sütun aralığı için geçerli sütun harfi bekleniyor: {tok.value!r}.",
            formula=self._formula,
            position=tok.position,
        )

    def _parse_col_range(
        self,
        sheet: str | None,
        external_book: str | None,
    ) -> AxisRangeNode:
        start_tok = self._advance()
        start_col, start_abs = self._parse_col_endpoint(start_tok)
        if self._current().type != TokenType.COLON:
            raise FormulaParseError(
                f"Mutlak sütun başvurusundan ({start_tok.value!r}) sonra ':' bekleniyor.",
                formula=self._formula,
                position=self._current().position,
            )
        self._advance()
        if self._current().type == TokenType.SHEET_PREFIX:
            self._advance()
        end_tok = self._advance()
        end_col, end_abs = self._parse_col_endpoint(end_tok)
        return AxisRangeNode(
            kind="col",
            start=start_col,
            end=end_col,
            start_abs=start_abs,
            end_abs=end_abs,
            sheet=sheet,
            external_book=external_book,
        )

    def _parse_row_endpoint(self, tok: Token) -> tuple[int, bool]:
        if tok.type == TokenType.ABS_ROW:
            match = _ROW_ONLY_RE.match(tok.value)
            if not match:
                raise FormulaParseError(
                    f"Geçersiz satır aralığı ucu: {tok.value!r}.",
                    formula=self._formula,
                    position=tok.position,
                )
            row_num = int(match.group("row"))
            if row_num < 1 or row_num > _MAX_EXCEL_ROW:
                raise FormulaParseError(
                    f"Satır aralığı Excel sınırları dışında: {tok.value!r}.",
                    formula=self._formula,
                    position=tok.position,
                )
            return row_num, True
        if _is_plain_row_number(tok):
            return int(tok.value), False
        raise FormulaParseError(
            f"Satır aralığı için geçerli satır numarası bekleniyor: {tok.value!r}.",
            formula=self._formula,
            position=tok.position,
        )

    def _parse_row_range(
        self,
        sheet: str | None,
        external_book: str | None,
    ) -> AxisRangeNode:
        start_tok = self._advance()
        start_row, start_abs = self._parse_row_endpoint(start_tok)
        if self._current().type != TokenType.COLON:
            raise FormulaParseError(
                f"Mutlak satır başvurusundan ({start_tok.value!r}) sonra ':' bekleniyor.",
                formula=self._formula,
                position=self._current().position,
            )
        self._advance()
        if self._current().type == TokenType.SHEET_PREFIX:
            self._advance()
        end_tok = self._advance()
        end_row, end_abs = self._parse_row_endpoint(end_tok)
        return AxisRangeNode(
            kind="row",
            start=start_row,
            end=end_row,
            start_abs=start_abs,
            end_abs=end_abs,
            sheet=sheet,
            external_book=external_book,
        )

    def _parse_func_call(self) -> FuncCallNode:
        name_tok = self._advance()
        self._advance()  # '(' tüket
        args: list[FormulaNode] = []

        if self._current().type == TokenType.RPAREN:
            self._advance()
            return FuncCallNode(name=name_tok.value.upper(), args=())

        while True:
            if self._current().type in {TokenType.COMMA, TokenType.RPAREN}:
                raise FormulaParseError(
                    f"Fonksiyon '{name_tok.value.upper()}' içinde eksik argüman.",
                    formula=self._formula,
                    position=self._current().position,
                )
            args.append(self._parse_comparison())
            next_tok = self._current()
            if next_tok.type == TokenType.COMMA:
                self._advance()
                if self._current().type == TokenType.RPAREN:
                    raise FormulaParseError(
                        f"Fonksiyon '{name_tok.value.upper()}' sonunda fazla virgül.",
                        formula=self._formula,
                        position=next_tok.position,
                    )
                continue
            if next_tok.type == TokenType.RPAREN:
                self._advance()
                return FuncCallNode(name=name_tok.value.upper(), args=tuple(args))
            raise FormulaParseError(
                f"Fonksiyon '{name_tok.value.upper()}' içinde ',' veya ')' bekleniyor, "
                f"bulunan: {next_tok.value!r}.",
                formula=self._formula,
                position=next_tok.position,
            )


def parse_formula(formula: str) -> FormulaNode:
    """Excel formülünü AST düğümüne ayrıştırır."""
    tokens = tokenize_formula(formula)
    return _FormulaParser(tokens, formula).parse()


def _format_number(value: int | float) -> str:
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, int):
        return str(value)
    if value.is_integer():
        return str(int(value))
    return str(value)


def _format_string(value: str) -> str:
    escaped = value.replace('"', '""')
    return f'"{escaped}"'


def _format_prefix(sheet: str | None, external_book: str | None) -> str:
    if external_book is None and sheet is None:
        return ""
    if external_book is not None:
        sheet_part = sheet or ""
        needs_quote = any(ch in _SHEET_QUOTE_CHARS for ch in external_book) or any(
            ch in _SHEET_QUOTE_CHARS for ch in sheet_part
        )
        if needs_quote:
            escaped_sheet = sheet_part.replace("'", "''")
            return f"'[{external_book}]{escaped_sheet}'!"
        return f"[{external_book}]{sheet_part}!"

    assert sheet is not None
    if any(ch in _SHEET_QUOTE_CHARS for ch in sheet):
        escaped_sheet = sheet.replace("'", "''")
        return f"'{escaped_sheet}'!"
    return f"{sheet}!"


def _format_a1_cell(node: CellRefNode, include_prefix: bool = True) -> str:
    prefix = _format_prefix(node.sheet, node.external_book) if include_prefix else ""
    col_part = f"${node.col}" if node.col_abs else node.col
    row_part = f"${node.row}" if node.row_abs else str(node.row)
    return f"{prefix}{col_part}{row_part}"


def _format_binary(
    node: BinaryOpNode,
    render_fn: Any,
) -> str:
    prec = _BINARY_PRECEDENCE[node.op]
    left_text = render_fn(node.left)
    if isinstance(node.left, BinaryOpNode) and _BINARY_PRECEDENCE[node.left.op] < prec:
        left_text = f"({left_text})"

    right_text = render_fn(node.right)
    if isinstance(node.right, BinaryOpNode):
        right_prec = _BINARY_PRECEDENCE[node.right.op]
        if right_prec < prec or (right_prec == prec and node.op in _NON_ASSOC_RIGHT_OPS):
            right_text = f"({right_text})"

    return f"{left_text}{node.op}{right_text}"


def _format_unary(node: UnaryOpNode, render_fn: Any) -> str:
    operand_text = render_fn(node.operand)
    if node.op == "%":
        if isinstance(node.operand, BinaryOpNode | UnaryOpNode):
            return f"({operand_text})%"
        return f"{operand_text}%"
    if isinstance(node.operand, BinaryOpNode):
        return f"{node.op}({operand_text})"
    return f"{node.op}{operand_text}"


def format_formula(ast: FormulaNode) -> str:
    """AST düğümünü standart A1 biçimli okunabilir Excel formülüne dönüştürür."""
    if isinstance(ast, NumberNode):
        return _format_number(ast.value)
    if isinstance(ast, StringNode):
        return _format_string(ast.value)
    if isinstance(ast, BooleanNode):
        return "TRUE" if ast.value else "FALSE"
    if isinstance(ast, ErrorNode):
        return ast.code
    if isinstance(ast, CellRefNode):
        return _format_a1_cell(ast)
    if isinstance(ast, RangeRefNode):
        same_scope = (
            ast.end.sheet == ast.start.sheet and ast.end.external_book == ast.start.external_book
        )
        start_text = _format_a1_cell(ast.start, include_prefix=True)
        end_text = _format_a1_cell(ast.end, include_prefix=not same_scope)
        return f"{start_text}:{end_text}"
    if isinstance(ast, AxisRangeNode):
        prefix = _format_prefix(ast.sheet, ast.external_book)
        start_str = f"${ast.start}" if ast.start_abs else str(ast.start)
        end_str = f"${ast.end}" if ast.end_abs else str(ast.end)
        return f"{prefix}{start_str}:{end_str}"
    if isinstance(ast, NameRefNode):
        return f"{_format_prefix(ast.sheet, ast.external_book)}{ast.name}"
    if isinstance(ast, UnaryOpNode):
        return _format_unary(ast, format_formula)
    if isinstance(ast, BinaryOpNode):
        return _format_binary(ast, format_formula)
    if isinstance(ast, FuncCallNode):
        args_text = ",".join(format_formula(arg) for arg in ast.args)
        return f"{ast.name.upper()}({args_text})"
    raise TypeError(f"Bilinmeyen AST düğüm tipi: {type(ast)!r}")


def _normalize_r1c1_cell(
    node: CellRefNode,
    base_row: int,
    base_col: int,
    include_prefix: bool = True,
) -> str:
    prefix = _format_prefix(node.sheet, node.external_book) if include_prefix else ""
    row_part = f"R{node.row}" if node.row_abs else f"R[{node.row - base_row}]"
    col_idx = node.col_index
    col_part = f"C{col_idx}" if node.col_abs else f"C[{col_idx - base_col}]"
    return f"{prefix}{row_part}{col_part}"


def _normalize_axis_endpoint(
    kind: str,
    endpoint: str | int,
    is_abs: bool,
    base_row: int,
    base_col: int,
) -> str:
    if kind == "col":
        col_idx = column_letter_to_index(str(endpoint))
        return f"C{col_idx}" if is_abs else f"C[{col_idx - base_col}]"
    row_num = int(endpoint)
    return f"R{row_num}" if is_abs else f"R[{row_num - base_row}]"


def normalize_formula_pattern(ast: FormulaNode, row: int, col: int) -> str:
    """AST'yi (row, col) hücresine göre R1C1 benzeri göreli örüntü imzasına dönüştürür."""
    if row < 1 or col < 1:
        raise ValueError(
            f"Satır ve sütun indeksleri 1 veya büyük olmalıdır: row={row}, col={col}"
        )

    def _render(node: FormulaNode) -> str:
        if isinstance(node, NumberNode):
            return _format_number(node.value)
        if isinstance(node, StringNode):
            return _format_string(node.value)
        if isinstance(node, BooleanNode):
            return "TRUE" if node.value else "FALSE"
        if isinstance(node, ErrorNode):
            return node.code
        if isinstance(node, CellRefNode):
            return _normalize_r1c1_cell(node, row, col, include_prefix=True)
        if isinstance(node, RangeRefNode):
            same_scope = (
                node.end.sheet == node.start.sheet
                and node.end.external_book == node.start.external_book
            )
            start_text = _normalize_r1c1_cell(node.start, row, col, include_prefix=True)
            end_text = _normalize_r1c1_cell(node.end, row, col, include_prefix=not same_scope)
            return f"{start_text}:{end_text}"
        if isinstance(node, AxisRangeNode):
            prefix = _format_prefix(node.sheet, node.external_book)
            start_text = _normalize_axis_endpoint(node.kind, node.start, node.start_abs, row, col)
            end_text = _normalize_axis_endpoint(node.kind, node.end, node.end_abs, row, col)
            return f"{prefix}{start_text}:{end_text}"
        if isinstance(node, NameRefNode):
            return f"{_format_prefix(node.sheet, node.external_book)}{node.name.upper()}"
        if isinstance(node, UnaryOpNode):
            return _format_unary(node, _render)
        if isinstance(node, BinaryOpNode):
            return _format_binary(node, _render)
        if isinstance(node, FuncCallNode):
            args_text = ",".join(_render(arg) for arg in node.args)
            return f"{node.name.upper()}({args_text})"
        raise TypeError(f"Bilinmeyen AST düğüm tipi: {type(node)!r}")

    return _render(ast)


def _extract_literal_value(node: FormulaNode) -> tuple[int | float | str | bool, str] | None:
    if isinstance(node, NumberNode):
        return node.value, "number"
    if isinstance(node, StringNode):
        return node.value, "string"
    if isinstance(node, BooleanNode):
        return node.value, "boolean"
    if isinstance(node, UnaryOpNode):
        if node.op in {"+", "-"}:
            inner = _extract_literal_value(node.operand)
            if inner is not None and inner[1] == "number":
                val = inner[0]
                assert isinstance(val, int | float)
                return (-val if node.op == "-" else val), "number"
        if node.op == "%":
            inner = _extract_literal_value(node.operand)
            if inner is not None and inner[1] == "number":
                val = inner[0]
                assert isinstance(val, int | float)
                return val / 100.0, "number"
    return None


def _extract_thresholds_from_expr(node: FormulaNode) -> list[ThresholdValue]:
    thresholds: list[ThresholdValue] = []

    def _walk(curr: FormulaNode) -> None:
        if isinstance(curr, BinaryOpNode):
            if curr.op in _COMPARISON_OPS:
                right_lit = _extract_literal_value(curr.right)
                left_lit = _extract_literal_value(curr.left)
                expr_text = format_formula(curr)
                if right_lit is not None:
                    val, kind = right_lit
                    thresholds.append(
                        ThresholdValue(
                            operator=curr.op,
                            value=val,
                            kind=kind,
                            expression=expr_text,
                        )
                    )
                elif left_lit is not None:
                    val, kind = left_lit
                    flipped = _FLIPPED_COMPARISON_OPS[curr.op]
                    thresholds.append(
                        ThresholdValue(
                            operator=flipped,
                            value=val,
                            kind=kind,
                            expression=expr_text,
                        )
                    )
                return
            _walk(curr.left)
            _walk(curr.right)
        elif isinstance(curr, UnaryOpNode):
            _walk(curr.operand)
        elif isinstance(curr, FuncCallNode) and curr.name.upper() in _LOGICAL_FUNCTIONS:
            for arg in curr.args:
                _walk(arg)

    _walk(node)
    return thresholds


def extract_conditional_chains(ast: FormulaNode) -> ConditionalChain:
    """AST içindeki koşullu formül zincirlerini, derinliğini ve eşik değerlerini çıkarır."""
    branches: list[ConditionalBranch] = []
    seen_functions: list[str] = []
    conditions: list[str] = []
    all_thresholds: list[ThresholdValue] = []
    seen_threshold_keys: set[tuple[str, str, int | float | str | bool, str]] = set()
    max_depth = 0

    def _record_function(name: str) -> None:
        if name not in seen_functions:
            seen_functions.append(name)

    def _record_thresholds(items: list[ThresholdValue]) -> None:
        for item in items:
            key = (item.operator, item.kind, item.value, item.expression)
            if key not in seen_threshold_keys:
                seen_threshold_keys.add(key)
                all_thresholds.append(item)

    def _walk(node: FormulaNode, depth: int) -> None:
        nonlocal max_depth

        if isinstance(node, FuncCallNode):
            fn = node.name.upper()
            if fn in _CONDITIONAL_FUNCTIONS:
                next_depth = depth + 1
                max_depth = max(max_depth, next_depth)
                _record_function(fn)

                if fn == "IF":
                    if node.args:
                        cond = node.args[0]
                        true_branch = node.args[1] if len(node.args) >= 2 else None
                        false_branch = node.args[2] if len(node.args) >= 3 else None
                        cond_text = format_formula(cond)
                        branch_thresholds = tuple(_extract_thresholds_from_expr(cond))
                        branches.append(
                            ConditionalBranch(
                                function=fn,
                                condition=cond,
                                condition_text=cond_text,
                                depth=next_depth,
                                thresholds=branch_thresholds,
                                true_branch=true_branch,
                                false_branch=false_branch,
                            )
                        )
                        conditions.append(cond_text)
                        _record_thresholds(list(branch_thresholds))
                    for arg in node.args:
                        _walk(arg, next_depth)
                    return

                if fn == "IFS":
                    for i in range(0, len(node.args), 2):
                        cond = node.args[i]
                        val = node.args[i + 1] if i + 1 < len(node.args) else None
                        cond_text = format_formula(cond)
                        branch_thresholds = tuple(_extract_thresholds_from_expr(cond))
                        branches.append(
                            ConditionalBranch(
                                function=fn,
                                condition=cond,
                                condition_text=cond_text,
                                depth=next_depth,
                                thresholds=branch_thresholds,
                                true_branch=val,
                                false_branch=None,
                            )
                        )
                        conditions.append(cond_text)
                        _record_thresholds(list(branch_thresholds))
                    for arg in node.args:
                        _walk(arg, next_depth)
                    return

                if fn in {"IFERROR", "IFNA"}:
                    if node.args:
                        guarded = node.args[0]
                        fallback = node.args[1] if len(node.args) >= 2 else None
                        cond_text = format_formula(guarded)
                        branch_thresholds = tuple(_extract_thresholds_from_expr(guarded))
                        branches.append(
                            ConditionalBranch(
                                function=fn,
                                condition=guarded,
                                condition_text=cond_text,
                                depth=next_depth,
                                thresholds=branch_thresholds,
                                true_branch=guarded,
                                false_branch=fallback,
                            )
                        )
                        conditions.append(cond_text)
                        _record_thresholds(list(branch_thresholds))
                    for arg in node.args:
                        _walk(arg, next_depth)
                    return

                if fn == "SWITCH" and node.args:
                    switch_expr = node.args[0]
                    switch_expr_text = format_formula(switch_expr)
                    arg_tail_len = len(node.args) - 1
                    pair_limit = arg_tail_len if arg_tail_len % 2 == 1 else len(node.args)
                    for i in range(1, pair_limit, 2):
                        case_node = node.args[i]
                        val_node = node.args[i + 1]
                        cond_node = BinaryOpNode(op="=", left=switch_expr, right=case_node)
                        cond_text = f"{switch_expr_text}={format_formula(case_node)}"
                        branch_thresholds = tuple(_extract_thresholds_from_expr(cond_node))
                        branches.append(
                            ConditionalBranch(
                                function=fn,
                                condition=cond_node,
                                condition_text=cond_text,
                                depth=next_depth,
                                thresholds=branch_thresholds,
                                true_branch=val_node,
                                false_branch=None,
                            )
                        )
                        conditions.append(cond_text)
                        _record_thresholds(list(branch_thresholds))
                    for arg in node.args:
                        _walk(arg, next_depth)
                    return

            for arg in node.args:
                _walk(arg, depth)
            return

        if isinstance(node, BinaryOpNode):
            _walk(node.left, depth)
            _walk(node.right, depth)
        elif isinstance(node, UnaryOpNode):
            _walk(node.operand, depth)

    _walk(ast, 0)
    return ConditionalChain(
        max_depth=max_depth,
        branch_count=len(branches),
        functions=tuple(seen_functions),
        conditions=tuple(conditions),
        thresholds=tuple(all_thresholds),
        branches=tuple(branches),
    )
