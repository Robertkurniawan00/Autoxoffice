"""
Excel formula tokenizer, recursive-descent AST parser, and reference extractor.
Supports nested functions, cross-sheet refs, quoted sheet names, ranges, and operators.
"""

from __future__ import annotations
from dataclasses import dataclass, field
from typing import List, Optional, Set, Tuple
import re


@dataclass
class Token:
    kind: str  # FUNC, CELL, RANGE, SHEET_PREFIX, NUMBER, STRING, BOOL, ERROR, OP, LPAREN, RPAREN, COMMA, COLON, EOF
    value: str
    pos: int = 0


class ASTNode:
    pass


@dataclass
class LiteralNode(ASTNode):
    kind: str  # number, string, bool, error
    value: str


@dataclass
class RefNode(ASTNode):
    sheet: Optional[str]
    ref: str  # e.g. "A1" or "A1:B10" or "$A$1"
    is_range: bool = False


@dataclass
class UnaryOpNode(ASTNode):
    op: str
    operand: ASTNode


@dataclass
class BinaryOpNode(ASTNode):
    op: str
    left: ASTNode
    right: ASTNode


@dataclass
class FuncCallNode(ASTNode):
    name: str
    args: List[ASTNode] = field(default_factory=list)


@dataclass
class InvokeNode(ASTNode):
    callee: ASTNode
    args: List[ASTNode] = field(default_factory=list)


_CELL_RE = re.compile(r"^\$?[A-Za-z]{1,3}\$?\d+$")


def tokenize(formula: str) -> List[Token]:
    s = formula.strip()
    if s.startswith("="):
        s = s[1:].strip()

    tokens: List[Token] = []
    i = 0
    n = len(s)

    while i < n:
        ch = s[i]

        if ch.isspace():
            i += 1
            continue

        # String literal "..."
        if ch == '"':
            j = i + 1
            buf = []
            while j < n:
                if s[j] == '"':
                    if j + 1 < n and s[j + 1] == '"':
                        buf.append('"')
                        j += 2
                        continue
                    break
                buf.append(s[j])
                j += 1
            tokens.append(Token("STRING", "".join(buf), i))
            i = j + 1
            continue

        # Quoted sheet reference 'My Sheet'!A1
        if ch == "'":
            j = i + 1
            buf = []
            while j < n:
                if s[j] == "'":
                    if j + 1 < n and s[j + 1] == "'":
                        buf.append("'")
                        j += 2
                        continue
                    break
                buf.append(s[j])
                j += 1
            j += 1  # skip closing '
            if j < n and s[j] == "!":
                tokens.append(Token("SHEET_PREFIX", "".join(buf), i))
                i = j + 1
                continue
            tokens.append(Token("IDENT", "".join(buf), i))
            i = j
            continue

        # Error literals like #REF!, #N/A, #DIV/0!, #VALUE!, #NAME?
        if ch == "#":
            m = re.match(r"#[A-Z0-9/]+[!?]?", s[i:], re.IGNORECASE)
            if m:
                tokens.append(Token("ERROR", m.group(0).upper(), i))
                i += len(m.group(0))
                continue

        # Two-char operators
        if s[i : i + 2] in ("<=", ">=", "<>"):
            tokens.append(Token("OP", s[i : i + 2], i))
            i += 2
            continue

        # Single-char operators & punctuation
        if ch in "+-*/^&=<>%":
            tokens.append(Token("OP", ch, i))
            i += 1
            continue
        if ch == "(":
            tokens.append(Token("LPAREN", ch, i))
            i += 1
            continue
        if ch == ")":
            tokens.append(Token("RPAREN", ch, i))
            i += 1
            continue
        if ch in (",", ";"):
            tokens.append(Token("COMMA", ",", i))
            i += 1
            continue
        if ch == ":":
            tokens.append(Token("COLON", ":", i))
            i += 1
            continue

        # Numbers (including decimals & scientific notation)
        if ch.isdigit() or (ch == "." and i + 1 < n and s[i + 1].isdigit()):
            m = re.match(r"(?:\d+\.?\d*|\.\d+)(?:[eE][+-]?\d+)?", s[i:])
            if m:
                tokens.append(Token("NUMBER", m.group(0), i))
                i += len(m.group(0))
                continue

        # Identifiers, functions, cell refs, unquoted sheet refs
        m = re.match(r"[\$A-Za-z_][\$A-Za-z0-9_.]*", s[i:])
        if m:
            word = m.group(0)
            end = i + len(word)
            if end < n and s[end] == "!":
                tokens.append(Token("SHEET_PREFIX", word, i))
                i = end + 1
                continue
            if end < n and s[end] == "(":
                tokens.append(Token("FUNC", word.upper(), i))
                i = end
                continue
            if word.upper() in ("TRUE", "FALSE"):
                tokens.append(Token("BOOL", word.upper(), i))
                i = end
                continue
            if _CELL_RE.match(word):
                tokens.append(Token("CELL", word.upper(), i))
                i = end
                continue
            tokens.append(Token("IDENT", word, i))
            i = end
            continue

        # Fallback unknown char
        tokens.append(Token("UNKNOWN", ch, i))
        i += 1

    tokens.append(Token("EOF", "", n))
    return tokens


class FormulaParser:
    def __init__(self, tokens: List[Token]):
        self.tokens = tokens
        self.pos = 0

    def peek(self) -> Token:
        return self.tokens[self.pos]

    def consume(self, kind: Optional[str] = None) -> Token:
        tok = self.tokens[self.pos]
        if kind and tok.kind != kind:
            raise ValueError(f"Expected {kind}, got {tok.kind} ({tok.value!r}) at pos {tok.pos}")
        self.pos += 1
        return tok

    def parse(self) -> ASTNode:
        if self.peek().kind == "EOF":
            return LiteralNode("string", "")
        node = self.parse_comparison()
        if self.peek().kind != "EOF":
            tok = self.peek()
            raise ValueError(f"Unexpected token {tok.kind} ({tok.value!r}) at pos {tok.pos}")
        return node

    def parse_comparison(self) -> ASTNode:
        node = self.parse_concat()
        while self.peek().kind == "OP" and self.peek().value in ("=", "<>", "<", ">", "<=", ">="):
            op = self.consume().value
            right = self.parse_concat()
            node = BinaryOpNode(op, node, right)
        return node

    def parse_concat(self) -> ASTNode:
        node = self.parse_add()
        while self.peek().kind == "OP" and self.peek().value == "&":
            op = self.consume().value
            right = self.parse_add()
            node = BinaryOpNode(op, node, right)
        return node

    def parse_add(self) -> ASTNode:
        node = self.parse_mul()
        while self.peek().kind == "OP" and self.peek().value in ("+", "-"):
            op = self.consume().value
            right = self.parse_mul()
            node = BinaryOpNode(op, node, right)
        return node

    def parse_mul(self) -> ASTNode:
        node = self.parse_pow()
        while self.peek().kind == "OP" and self.peek().value in ("*", "/"):
            op = self.consume().value
            right = self.parse_pow()
            node = BinaryOpNode(op, node, right)
        return node

    def parse_pow(self) -> ASTNode:
        node = self.parse_unary()
        while self.peek().kind == "OP" and self.peek().value == "^":
            op = self.consume().value
            right = self.parse_unary()
            node = BinaryOpNode(op, node, right)
        return node

    def parse_unary(self) -> ASTNode:
        if self.peek().kind == "OP" and self.peek().value in ("+", "-"):
            op = self.consume().value
            return UnaryOpNode(op, self.parse_unary())
        node = self.parse_postfix()
        return node

    def _parse_call_args(self) -> List[ASTNode]:
        self.consume("LPAREN")
        args: List[ASTNode] = []
        if self.peek().kind != "RPAREN":
            while True:
                if self.peek().kind == "COMMA":
                    args.append(LiteralNode("string", ""))
                else:
                    args.append(self.parse_comparison())
                if self.peek().kind == "COMMA":
                    self.consume("COMMA")
                    if self.peek().kind == "RPAREN":
                        args.append(LiteralNode("string", ""))
                        break
                else:
                    break
        self.consume("RPAREN")
        return args

    def parse_postfix(self) -> ASTNode:
        node = self.parse_primary()
        while True:
            if self.peek().kind == "LPAREN":
                node = InvokeNode(node, self._parse_call_args())
            elif self.peek().kind == "OP" and self.peek().value == "%":
                self.consume()
                node = UnaryOpNode("%", node)
            else:
                break
        return node

    def parse_primary(self) -> ASTNode:
        tok = self.peek()

        if tok.kind == "NUMBER":
            first = self.consume()
            if self.peek().kind == "COLON":
                self.consume("COLON")
                second = self.consume("NUMBER")
                return RefNode(sheet=None, ref=f"{first.value}:{second.value}", is_range=True)
            return LiteralNode("number", first.value)
        if tok.kind == "STRING":
            self.consume()
            return LiteralNode("string", tok.value)
        if tok.kind == "BOOL":
            self.consume()
            return LiteralNode("bool", tok.value)
        if tok.kind == "ERROR":
            self.consume()
            return LiteralNode("error", tok.value)

        if tok.kind == "LPAREN":
            self.consume("LPAREN")
            inner = self.parse_comparison()
            self.consume("RPAREN")
            return inner

        if tok.kind == "FUNC":
            fn = self.consume("FUNC").value
            return FuncCallNode(fn, self._parse_call_args())

        if tok.kind == "SHEET_PREFIX":
            sheet = self.consume("SHEET_PREFIX").value
            return self._parse_ref_after_optional_sheet(sheet)

        if tok.kind in ("CELL", "IDENT"):
            return self._parse_ref_after_optional_sheet(None)

        raise ValueError(f"Unexpected token {tok.kind} ({tok.value!r}) at pos {tok.pos}")

    def _parse_ref_after_optional_sheet(self, sheet: Optional[str]) -> ASTNode:
        first = self.consume()
        if self.peek().kind == "COLON":
            self.consume("COLON")
            if self.peek().kind == "SHEET_PREFIX":
                rhs_sheet = self.consume("SHEET_PREFIX").value
                second = self.consume()
                return RefNode(sheet=sheet or rhs_sheet, ref=f"{first.value}:{second.value}", is_range=True)
            second = self.consume()
            return RefNode(sheet=sheet, ref=f"{first.value}:{second.value}", is_range=True)
        return RefNode(sheet=sheet, ref=first.value, is_range=False)


def parse_formula(formula: str) -> ASTNode:
    tokens = tokenize(formula)
    return FormulaParser(tokens).parse()


def extract_references(node: ASTNode, default_sheet: str) -> Tuple[Set[Tuple[str, str]], Set[Tuple[str, str]]]:
    """
    Returns (cell_refs, range_refs) where each element is (sheet_name, clean_ref).
    """
    cells: Set[Tuple[str, str]] = set()
    ranges: Set[Tuple[str, str]] = set()

    def walk(n: ASTNode) -> None:
        if isinstance(n, RefNode):
            sh = n.sheet or default_sheet
            clean = n.ref.replace("$", "").upper()
            if n.is_range or ":" in clean:
                ranges.add((sh, clean))
            elif _CELL_RE.match(clean):
                cells.add((sh, clean))
        elif isinstance(n, UnaryOpNode):
            walk(n.operand)
        elif isinstance(n, BinaryOpNode):
            walk(n.left)
            walk(n.right)
        elif isinstance(n, FuncCallNode):
            for a in n.args:
                walk(a)
        elif isinstance(n, InvokeNode):
            walk(n.callee)
            for a in n.args:
                walk(a)

    walk(node)
    return cells, ranges


def expand_range_cells(
    range_ref: str,
    max_cells: int = 10000,
    sheet_dims: Optional[Tuple[int, int]] = None,
) -> List[str]:
    """Expands an A1:B10, A:B, or 1:5 range into individual cell coordinates (capped for safety)."""
    clean = range_ref.replace("$", "").upper()
    if ":" not in clean:
        return [clean] if _CELL_RE.match(clean) else []
    left, right = clean.split(":", 1)
    m1 = re.match(r"^([A-Z]+)(\d+)$", left)
    m2 = re.match(r"^([A-Z]+)(\d+)$", right)
    if m1 and m2:
        c1, r1 = col_to_idx(m1.group(1)), int(m1.group(2))
        c2, r2 = col_to_idx(m2.group(1)), int(m2.group(2))
    elif re.match(r"^[A-Z]+$", left) and re.match(r"^[A-Z]+$", right):
        c1, c2 = col_to_idx(left), col_to_idx(right)
        r1, r2 = 1, max(1, sheet_dims[0] if sheet_dims else 100)
    elif re.match(r"^\d+$", left) and re.match(r"^\d+$", right):
        r1, r2 = int(left), int(right)
        c1, c2 = 1, max(1, sheet_dims[1] if sheet_dims else 26)
    else:
        return []
    c_lo, c_hi = min(c1, c2), max(c1, c2)
    r_lo, r_hi = min(r1, r2), max(r1, r2)
    out: List[str] = []
    for r in range(r_lo, r_hi + 1):
        for c in range(c_lo, c_hi + 1):
            out.append(f"{idx_to_col(c)}{r}")
            if len(out) >= max_cells:
                return out
    return out


def col_to_idx(col: str) -> int:
    res = 0
    for ch in col.upper():
        res = res * 26 + (ord(ch) - ord("A") + 1)
    return res


def idx_to_col(idx: int) -> str:
    chars = []
    while idx > 0:
        idx, rem = divmod(idx - 1, 26)
        chars.append(chr(ord("A") + rem))
    return "".join(reversed(chars))
