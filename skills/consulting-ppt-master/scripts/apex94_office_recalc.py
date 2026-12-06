"""APEX V7.1.0 P0-05 Real Excel Formula AST, Dependency DAG & Safe Recalculation Engine.

Zero eval() usage. Provides:
- Tokenizer + recursive-descent AST parser for Excel formulas
- Sheet/cell/defined-name/external-link validation + dependency graph cycle detection
- Scoped abstract evaluation (IFERROR / IF guard scoping, constant-folded zero div, cell expr zero div)
- Isolated clone-based Windows Excel COM (AutomationSecurity=3, UpdateLinks=0) and LibreOffice recalculation
"""
from __future__ import annotations

import dataclasses
import hashlib
import json
import math
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path
from typing import Any

import openpyxl

MAX_EXCEL_COL = 16384  # XFD
MAX_EXCEL_ROW = 1048576
EXCEL_ERROR_RE = re.compile(r'#(DIV/0!|VALUE!|REF!|NAME\?|N/A|NUM!|NULL!|SPILL!|CALC!)')

SUPPORTED_EXCEL_FUNCS: frozenset[str] = frozenset({
    'SUM', 'AVERAGE', 'MIN', 'MAX', 'COUNT', 'COUNTA', 'COUNTIF', 'COUNTIFS',
    'SUMIF', 'SUMIFS', 'AVERAGEIF', 'AVERAGEIFS', 'SUMPRODUCT',
    'IF', 'IFS', 'IFERROR', 'IFNA', 'AND', 'OR', 'NOT', 'ISNUMBER', 'ISBLANK', 'ISERROR',
    'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'ABS', 'SQRT', 'POWER', 'MOD', 'CEILING', 'FLOOR',
    'VLOOKUP', 'HLOOKUP', 'INDEX', 'MATCH', 'XLOOKUP', 'CHOOSE', 'OFFSET', 'ROW', 'COLUMN', 'ROWS', 'COLUMNS',
    'LEN', 'LEFT', 'RIGHT', 'MID', 'TRIM', 'UPPER', 'LOWER', 'TEXT', 'VALUE', 'CONCAT', 'CONCATENATE',
    'DATE', 'YEAR', 'MONTH', 'DAY', 'TODAY', 'NOW', 'NETWORKDAYS', 'WORKDAY',
    'NPV', 'IRR', 'PMT', 'PV', 'FV', 'SLN', 'STDEV', 'STDEV.S', 'STDEV.P', 'MEDIAN',
})

VOLATILE_FUNCS: frozenset[str] = frozenset({'TODAY', 'NOW', 'RAND', 'RANDBETWEEN', 'OFFSET', 'INDIRECT'})


def col_letters_to_index(col_str: str) -> int:
    total = 0
    for ch in col_str.upper():
        if not ('A' <= ch <= 'Z'):
            return MAX_EXCEL_COL + 1
        total = total * 26 + (ord(ch) - ord('A') + 1)
    return total


@dataclasses.dataclass(frozen=True)
class Token:
    kind: str  # NUM, STR, BOOL, ERR, REF, FUNC, NAME, OP, LPAREN, RPAREN, COMMA, COLON, EOF
    value: str
    pos: int


class FormulaSyntaxError(ValueError):
    pass


class _UnknownVal:
    """Sentinel representing an unknown numeric/dynamic value during abstract evaluation."""
    def __init__(self, reason: str = 'unknown') -> None:
        self.reason = reason


UNKNOWN = _UnknownVal()


def tokenize_excel_formula(raw_formula: str) -> list[Token]:
    """Tokenize an Excel formula string (starting with '=')."""
    s = raw_formula.strip()
    if not s.startswith('='):
        raise FormulaSyntaxError('Formula must start with "="')
    src = s[1:]
    n = len(src)
    i = 0
    tokens: list[Token] = []

    while i < n:
        ch = src[i]
        if ch.isspace():
            i += 1
            continue

        # String literal "..."
        if ch == '"':
            j = i + 1
            buf: list[str] = []
            closed = False
            while j < n:
                if src[j] == '"':
                    if j + 1 < n and src[j + 1] == '"':
                        buf.append('"')
                        j += 2
                    else:
                        closed = True
                        j += 1
                        break
                else:
                    buf.append(src[j])
                    j += 1
            if not closed:
                raise FormulaSyntaxError(f'Unterminated string literal at {i}')
            tokens.append(Token('STR', ''.join(buf), i))
            i = j
            continue

        # External workbook ref [book.xlsx]...
        if ch == '[':
            end_b = src.find(']', i + 1)
            if end_b == -1:
                raise FormulaSyntaxError(f'Unterminated external workbook reference at {i}')
            rest_m = re.match(r"([^!+\-*/^&=<>,()\s]+!\$?[A-Z]{1,4}\$?\d+)", src[end_b + 1 :], re.I)
            full_tok = src[i : end_b + 1 + (rest_m.end() if rest_m else 0)]
            tokens.append(Token('EXT_REF', full_tok, i))
            i += len(full_tok)
            continue

        # Quoted sheet reference 'Sheet Name'!A1
        if ch == "'":
            j = i + 1
            buf = []
            closed = False
            while j < n:
                if src[j] == "'":
                    if j + 1 < n and src[j + 1] == "'":
                        buf.append("'")
                        j += 2
                    else:
                        closed = True
                        j += 1
                        break
                else:
                    buf.append(src[j])
                    j += 1
            if not closed or j >= n or src[j] != '!':
                raise FormulaSyntaxError(f'Malformed quoted sheet reference at {i}')
            j += 1  # skip '!'
            m_cell = re.match(r'\$?([A-Za-z]{1,4})\$?(\d{1,8})', src[j:])
            if not m_cell:
                raise FormulaSyntaxError(f'Expected cell reference after sheet ! at {j}')
            sheet_name = ''.join(buf)
            cell_part = m_cell.group(0).upper().replace('$', '')
            tokens.append(Token('REF', f'{sheet_name}!{cell_part}', i))
            i = j + m_cell.end()
            continue

        # Error literals (#DIV/0!, #N/A, etc.)
        if ch == '#':
            m_err = re.match(r'#[A-Z0-9/]+[!?]?', src[i:], re.I)
            if m_err:
                tokens.append(Token('ERR', m_err.group(0).upper(), i))
                i += m_err.end()
                continue

        # Two-char operators
        if src[i : i + 2] in ('<>', '<=', '>='):
            tokens.append(Token('OP', src[i : i + 2], i))
            i += 2
            continue

        if ch in '+-*/^&=<>':
            tokens.append(Token('OP', ch, i))
            i += 1
            continue
        if ch == '(':
            tokens.append(Token('LPAREN', ch, i))
            i += 1
            continue
        if ch == ')':
            tokens.append(Token('RPAREN', ch, i))
            i += 1
            continue
        if ch == ',':
            tokens.append(Token('COMMA', ch, i))
            i += 1
            continue
        if ch == ':':
            tokens.append(Token('COLON', ch, i))
            i += 1
            continue

        # Number literal
        if ch.isdigit() or (ch == '.' and i + 1 < n and src[i + 1].isdigit()):
            m_num = re.match(r'\d+(?:\.\d+)?(?:[eE][+-]?\d+)?', src[i:])
            if not m_num:
                raise FormulaSyntaxError(f'Invalid numeric literal at {i}')
            tokens.append(Token('NUM', m_num.group(0), i))
            i += m_num.end()
            continue

        # Identifiers: Unquoted Sheet!Cell, Function(, CellRef, BOOL, or DefinedName
        m_sh = re.match(r'([A-Za-z_가-힣][A-Za-z0-9_.가-힣]*)!\$?([A-Za-z]{1,4})\$?(\d{1,8})', src[i:])
        if m_sh:
            sh = m_sh.group(1)
            cell_part = f'{m_sh.group(2).upper()}{m_sh.group(3)}'
            tokens.append(Token('REF', f'{sh}!{cell_part}', i))
            i += m_sh.end()
            continue

        m_cell = re.match(r'\$?([A-Za-z]{1,4})\$?(\d{1,8})(?![A-Za-z0-9_(.])', src[i:])
        if m_cell:
            tokens.append(Token('REF', f'{m_cell.group(1).upper()}{m_cell.group(2)}', i))
            i += m_cell.end()
            continue

        m_id = re.match(r'[A-Za-z_가-힣][A-Za-z0-9_.가-힣]*', src[i:])
        if m_id:
            ident = m_id.group(0)
            nxt_i = i + m_id.end()
            # Peek past whitespace for '('
            k = nxt_i
            while k < n and src[k].isspace():
                k += 1
            if k < n and src[k] == '(':
                tokens.append(Token('FUNC', ident.upper(), i))
            elif ident.upper() in ('TRUE', 'FALSE'):
                tokens.append(Token('BOOL', ident.upper(), i))
            else:
                tokens.append(Token('NAME', ident, i))
            i = nxt_i
            continue

        raise FormulaSyntaxError(f'Unexpected character {ch!r} at pos {i}')

    tokens.append(Token('EOF', '', n))
    return tokens


# AST Node classes
@dataclasses.dataclass(frozen=True)
class LiteralNode:
    value: Any


@dataclasses.dataclass(frozen=True)
class CellRefNode:
    sheet: str | None
    coord: str
    is_external: bool = False


@dataclasses.dataclass(frozen=True)
class RangeRefNode:
    sheet: str | None
    start_coord: str
    end_coord: str


@dataclasses.dataclass(frozen=True)
class DefinedNameNode:
    name: str


@dataclasses.dataclass(frozen=True)
class UnaryOpNode:
    op: str
    operand: Any


@dataclasses.dataclass(frozen=True)
class BinOpNode:
    op: str
    left: Any
    right: Any


@dataclasses.dataclass(frozen=True)
class FuncCallNode:
    name: str
    args: tuple[Any, ...]


class _FormulaParser:
    def __init__(self, tokens: list[Token]) -> None:
        self.tokens = tokens
        self.pos = 0

    def peek(self) -> Token:
        return self.tokens[self.pos]

    def consume(self, expected_kind: str | None = None) -> Token:
        tok = self.tokens[self.pos]
        if expected_kind and tok.kind != expected_kind:
            raise FormulaSyntaxError(f'Expected {expected_kind}, got {tok.kind} ({tok.value!r})')
        self.pos += 1
        return tok

    def parse(self) -> Any:
        node = self._parse_cmp()
        if self.peek().kind != 'EOF':
            raise FormulaSyntaxError(f'Unexpected trailing token {self.peek().value!r}')
        return node

    def _parse_cmp(self) -> Any:
        node = self._parse_concat()
        while self.peek().kind == 'OP' and self.peek().value in ('=', '<>', '<', '<=', '>', '>='):
            op = self.consume().value
            node = BinOpNode(op, node, self._parse_concat())
        return node

    def _parse_concat(self) -> Any:
        node = self._parse_add()
        while self.peek().kind == 'OP' and self.peek().value == '&':
            op = self.consume().value
            node = BinOpNode(op, node, self._parse_add())
        return node

    def _parse_add(self) -> Any:
        node = self._parse_mul()
        while self.peek().kind == 'OP' and self.peek().value in ('+', '-'):
            op = self.consume().value
            node = BinOpNode(op, node, self._parse_mul())
        return node

    def _parse_mul(self) -> Any:
        node = self._parse_pow()
        while self.peek().kind == 'OP' and self.peek().value in ('*', '/'):
            op = self.consume().value
            node = BinOpNode(op, node, self._parse_pow())
        return node

    def _parse_pow(self) -> Any:
        node = self._parse_unary()
        if self.peek().kind == 'OP' and self.peek().value == '^':
            op = self.consume().value
            node = BinOpNode(op, node, self._parse_pow())
        return node

    def _parse_unary(self) -> Any:
        if self.peek().kind == 'OP' and self.peek().value in ('+', '-'):
            op = self.consume().value
            return UnaryOpNode(op, self._parse_unary())
        return self._parse_primary()

    def _parse_primary(self) -> Any:
        tok = self.peek()
        if tok.kind == 'NUM':
            self.consume()
            return LiteralNode(float(tok.value))
        if tok.kind == 'STR':
            self.consume()
            return LiteralNode(tok.value)
        if tok.kind == 'BOOL':
            self.consume()
            return LiteralNode(tok.value == 'TRUE')
        if tok.kind == 'ERR':
            self.consume()
            return LiteralNode(tok.value)
        if tok.kind == 'EXT_REF':
            self.consume()
            return CellRefNode(None, tok.value, is_external=True)
        if tok.kind == 'REF':
            self.consume()
            sh, coord = (tok.value.split('!', 1) if '!' in tok.value else (None, tok.value))
            if self.peek().kind == 'COLON':
                self.consume('COLON')
                end_tok = self.consume('REF')
                end_sh, end_coord = (end_tok.value.split('!', 1) if '!' in end_tok.value else (sh, end_tok.value))
                return RangeRefNode(sh or end_sh, coord, end_coord)
            return CellRefNode(sh, coord)
        if tok.kind == 'FUNC':
            fn = self.consume().value
            self.consume('LPAREN')
            args: list[Any] = []
            if self.peek().kind != 'RPAREN':
                args.append(self._parse_cmp())
                while self.peek().kind == 'COMMA':
                    self.consume('COMMA')
                    args.append(self._parse_cmp())
            self.consume('RPAREN')
            return FuncCallNode(fn, tuple(args))
        if tok.kind == 'NAME':
            self.consume()
            return DefinedNameNode(tok.value)
        if tok.kind == 'LPAREN':
            self.consume('LPAREN')
            inner = self._parse_cmp()
            self.consume('RPAREN')
            return inner
        raise FormulaSyntaxError(f'Unexpected token {tok.kind} ({tok.value!r})')


def parse_excel_formula(raw_formula: str) -> Any:
    tokens = tokenize_excel_formula(raw_formula)
    return _FormulaParser(tokens).parse()


def _split_coord(coord: str) -> tuple[int, int]:
    m = re.fullmatch(r'([A-Z]{1,4})(\d{1,8})', coord.upper())
    if not m:
        return MAX_EXCEL_COL + 1, MAX_EXCEL_ROW + 1
    return col_letters_to_index(m.group(1)), int(m.group(2))


def _resolve_cell_ref(
    wb: Any,
    ws: Any,
    sheet_name: str | None,
    coord: str,
    issues: list[str],
    ctx_label: str,
    visiting: set[tuple[str, str]],
) -> Any:
    col_i, row_i = _split_coord(coord)
    if col_i > MAX_EXCEL_COL or row_i < 1 or row_i > MAX_EXCEL_ROW:
        issues.append(f'{ctx_label}: out-of-range cell reference {coord}')
        return UNKNOWN

    target_ws = ws
    if sheet_name is not None:
        if sheet_name not in wb.sheetnames:
            issues.append(f'{ctx_label}: missing sheet reference {sheet_name!r}')
            return UNKNOWN
        target_ws = wb[sheet_name]

    key = (target_ws.title, coord.upper())
    if key in visiting:
        issues.append(f'{ctx_label}: circular reference via {target_ws.title}!{coord}')
        return UNKNOWN

    val = target_ws[coord].value
    if val is None:
        return 0.0
    if isinstance(val, (int, float)) and not isinstance(val, bool):
        return float(val)
    if isinstance(val, str):
        s = val.strip()
        if s.startswith('='):
            visiting_next = set(visiting)
            visiting_next.add(key)
            sub_issues: list[str] = []
            try:
                ast_node = parse_excel_formula(s)
                res = _eval_ast(wb, target_ws, ast_node, sub_issues, f'{target_ws.title}!{coord}', visiting_next, protected_errors=False)
                for si in sub_issues:
                    if 'circular reference' in si:
                        issues.append(si)
                return res
            except Exception:
                return UNKNOWN
        if EXCEL_ERROR_RE.search(s):
            return s
        try:
            return float(s)
        except ValueError:
            return s
    return val


def _eval_range(wb: Any, ws: Any, node: RangeRefNode, issues: list[str], ctx_label: str) -> list[Any]:
    target_ws = ws
    if node.sheet is not None:
        if node.sheet not in wb.sheetnames:
            issues.append(f'{ctx_label}: missing sheet reference {node.sheet!r}')
            return []
        target_ws = wb[node.sheet]
    c1, r1 = _split_coord(node.start_coord)
    c2, r2 = _split_coord(node.end_coord)
    if c1 > MAX_EXCEL_COL or c2 > MAX_EXCEL_COL or r1 < 1 or r2 < 1 or r1 > MAX_EXCEL_ROW or r2 > MAX_EXCEL_ROW:
        issues.append(f'{ctx_label}: out-of-range range {node.start_coord}:{node.end_coord}')
        return []
    vals: list[Any] = []
    for row in target_ws.iter_rows(min_row=min(r1, r2), max_row=max(r1, r2), min_col=min(c1, c2), max_col=max(c1, c2)):
        for cell in row:
            vals.append(cell.value)
    return vals


def _num_or_none(v: Any) -> float | None:
    if isinstance(v, _UnknownVal) or isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)):
        return float(v)
    return None


def _eval_ast(
    wb: Any,
    ws: Any,
    node: Any,
    issues: list[str],
    ctx_label: str,
    visiting: set[tuple[str, str]],
    *,
    protected_errors: bool = False,
) -> Any:
    if isinstance(node, LiteralNode):
        return node.value

    if isinstance(node, DefinedNameNode):
        dn = getattr(wb, 'defined_names', None)
        if dn is None or node.name not in dn:
            issues.append(f'{ctx_label}: unknown defined name {node.name!r}')
        return UNKNOWN

    if isinstance(node, CellRefNode):
        if node.is_external:
            issues.append(f'{ctx_label}: external workbook link blocked {node.coord!r}')
            return UNKNOWN
        return _resolve_cell_ref(wb, ws, node.sheet, node.coord, issues, ctx_label, visiting)

    if isinstance(node, RangeRefNode):
        return _eval_range(wb, ws, node, issues, ctx_label)

    if isinstance(node, UnaryOpNode):
        v = _eval_ast(wb, ws, node.operand, issues, ctx_label, visiting, protected_errors=protected_errors)
        nv = _num_or_none(v)
        if nv is None:
            return UNKNOWN
        return -nv if node.op == '-' else nv

    if isinstance(node, BinOpNode):
        lv = _eval_ast(wb, ws, node.left, issues, ctx_label, visiting, protected_errors=protected_errors)
        rv = _eval_ast(wb, ws, node.right, issues, ctx_label, visiting, protected_errors=protected_errors)
        if node.op == '&':
            if isinstance(lv, _UnknownVal) or isinstance(rv, _UnknownVal):
                return UNKNOWN
            return f'{lv}{rv}'
        ln = _num_or_none(lv)
        rn = _num_or_none(rv)
        if node.op == '/':
            if rn is not None and abs(rn) < 1e-12:
                if not protected_errors:
                    kind = 'literal division by zero' if isinstance(node.right, LiteralNode) else 'division by zero'
                    issues.append(f'{ctx_label}: {kind} in AST ({node.right})')
                return '#DIV/0!'
            if ln is None or rn is None:
                return UNKNOWN
            return ln / rn
        if ln is None or rn is None:
            return UNKNOWN
        if node.op == '+':
            return ln + rn
        if node.op == '-':
            return ln - rn
        if node.op == '*':
            return ln * rn
        if node.op == '^':
            return ln ** rn
        if node.op == '=':
            return abs(ln - rn) < 1e-12
        if node.op == '<>':
            return abs(ln - rn) >= 1e-12
        if node.op == '<':
            return ln < rn
        if node.op == '<=':
            return ln <= rn
        if node.op == '>':
            return ln > rn
        if node.op == '>=':
            return ln >= rn
        return UNKNOWN

    if isinstance(node, FuncCallNode):
        fn = node.name.upper()
        if fn not in SUPPORTED_EXCEL_FUNCS:
            issues.append(f'{ctx_label}: unknown Excel function {fn!r}')
            return UNKNOWN

        # Scoped guard for IFERROR / IFNA: only protect first argument!
        if fn in ('IFERROR', 'IFNA') and len(node.args) >= 2:
            sub_issues: list[str] = []
            primary = _eval_ast(wb, ws, node.args[0], sub_issues, ctx_label, visiting, protected_errors=True)
            # Propagate structural issues (unknown functions, missing sheets, cycles, external links)
            for si in sub_issues:
                if 'division by zero' not in si:
                    issues.append(si)
            fallback = _eval_ast(wb, ws, node.args[1], issues, ctx_label, visiting, protected_errors=protected_errors)
            if isinstance(primary, str) and primary.startswith('#'):
                return fallback
            return primary

        # Scoped guard for IF(cond, t_expr, f_expr)
        if fn == 'IF' and len(node.args) >= 2:
            cond_val = _eval_ast(wb, ws, node.args[0], issues, ctx_label, visiting, protected_errors=protected_errors)
            if cond_val is True:
                t_val = _eval_ast(wb, ws, node.args[1], issues, ctx_label, visiting, protected_errors=protected_errors)
                if len(node.args) >= 3:
                    _eval_ast(wb, ws, node.args[2], [], ctx_label, visiting, protected_errors=True)
                return t_val
            if cond_val is False:
                _eval_ast(wb, ws, node.args[1], [], ctx_label, visiting, protected_errors=True)
                if len(node.args) >= 3:
                    return _eval_ast(wb, ws, node.args[2], issues, ctx_label, visiting, protected_errors=protected_errors)
                return False
            # Unknown condition: validate both branches without falsely failing guarded denominator checks
            _eval_ast(wb, ws, node.args[1], issues, ctx_label, visiting, protected_errors=True)
            if len(node.args) >= 3:
                _eval_ast(wb, ws, node.args[2], issues, ctx_label, visiting, protected_errors=True)
            return UNKNOWN

        arg_vals = [
            _eval_ast(wb, ws, a, issues, ctx_label, visiting, protected_errors=protected_errors)
            for a in node.args
        ]
        flat_nums: list[float] = []
        for av in arg_vals:
            if isinstance(av, list):
                for item in av:
                    if isinstance(item, (int, float)) and not isinstance(item, bool):
                        flat_nums.append(float(item))
            else:
                nv = _num_or_none(av)
                if nv is not None:
                    flat_nums.append(nv)

        if fn == 'SUM':
            return sum(flat_nums) if flat_nums else 0.0
        if fn == 'AVERAGE':
            return (sum(flat_nums) / len(flat_nums)) if flat_nums else UNKNOWN
        if fn == 'MIN':
            return min(flat_nums) if flat_nums else 0.0
        if fn == 'MAX':
            return max(flat_nums) if flat_nums else 0.0
        if fn == 'COUNT':
            return float(len(flat_nums))
        if fn == 'ABS' and arg_vals:
            nv = _num_or_none(arg_vals[0])
            return abs(nv) if nv is not None else UNKNOWN
        if fn == 'ROUND' and len(arg_vals) >= 2:
            nv = _num_or_none(arg_vals[0])
            dv = _num_or_none(arg_vals[1])
            return round(nv, int(dv)) if (nv is not None and dv is not None) else UNKNOWN
        return UNKNOWN

    return UNKNOWN


def audit_single_formula_ast(wb: Any, ws: Any, cell_coord: str, raw_formula: str) -> list[str]:
    """Audit a single Excel formula via real tokenizer, parser, DAG cycle check & scoped abstract eval."""
    ctx_label = f'{ws.title}!{cell_coord}'
    issues: list[str] = []
    try:
        ast_node = parse_excel_formula(raw_formula)
    except FormulaSyntaxError as exc:
        return [f'{ctx_label}: {exc} in {raw_formula}']
    _eval_ast(
        wb,
        ws,
        ast_node,
        issues,
        ctx_label,
        {(ws.title, cell_coord.upper())},
        protected_errors=False,
    )
    return issues


def recalc_workbook_safe(
    xlsx_path: str | Path,
    *,
    prefer_com: bool = True,
    timeout_sec: int = 90,
) -> dict[str, Any]:
    """Recalculate a workbook on an isolated clone via Excel COM (safe flags) and/or LibreOffice."""
    src = Path(xlsx_path).resolve()
    if not src.is_file():
        return {'executed': False, 'status': 'MISSING_FILE', 'errors': [str(src)]}

    com_res: dict[str, Any] = {'executed': False, 'status': 'NOT_ATTEMPTED'}
    lo_res: dict[str, Any] = {'executed': False, 'status': 'NOT_ATTEMPTED'}

    with tempfile.TemporaryDirectory(prefix='apex94-recalc-') as tmp_dir:
        tmp = Path(tmp_dir)
        if prefer_com and sys.platform == 'win32':
            com_clone = tmp / f'com_{src.name}'
            shutil.copyfile(src, com_clone)
            com_script = (
                "import sys, json, openpyxl, win32com.client\n"
                "p = sys.argv[1]\n"
                "excel = win32com.client.DispatchEx('Excel.Application')\n"
                "excel.Visible = False\n"
                "excel.DisplayAlerts = False\n"
                "excel.AutomationSecurity = 3\n"
                "errs = []\n"
                "none_formulas = []\n"
                "try:\n"
                "    wb = excel.Workbooks.Open(p, UpdateLinks=0, ReadOnly=False)\n"
                "    try:\n"
                "        excel.CalculateFullRebuild()\n"
                "        wb.Save()\n"
                "    finally:\n"
                "        wb.Close(SaveChanges=True)\n"
                "finally:\n"
                "    excel.Quit()\n"
                "wb_f = openpyxl.load_workbook(p, data_only=False)\n"
                "wb_v = openpyxl.load_workbook(p, data_only=True)\n"
                "try:\n"
                "    for sh in wb_f.sheetnames:\n"
                "        ws_f, ws_v = wb_f[sh], wb_v[sh]\n"
                "        for row in ws_f.iter_rows():\n"
                "            for cf in row:\n"
                "                if isinstance(cf.value, str) and cf.value.startswith('='):\n"
                "                    cv = ws_v[cf.coordinate].value\n"
                "                    if cv is None:\n"
                "                        none_formulas.append(f'{sh}!{cf.coordinate}')\n"
                "                    elif any(err in str(cv) for err in ('#DIV/0!','#VALUE!','#REF!','#NAME?','#N/A','#NUM!','#NULL!')):\n"
                "                        errs.append(f'{sh}!{cf.coordinate}:{cv}')\n"
                "finally:\n"
                "    wb_f.close(); wb_v.close()\n"
                "print(json.dumps({'errors': errs, 'none_formulas': none_formulas}))\n"
            )
            try:
                cp = subprocess.run(
                    [sys.executable, '-c', com_script, str(com_clone)],
                    capture_output=True, text=True, timeout=timeout_sec,
                )
                if cp.returncode == 0 and cp.stdout.strip():
                    data = json.loads(cp.stdout.strip().splitlines()[-1])
                    errs = list(data.get('errors', []))
                    nones = list(data.get('none_formulas', []))
                    ok = (not errs) and (not nones)
                    if ok:
                        shutil.copyfile(com_clone, src)
                    com_res = {
                        'executed': True,
                        'evaluation_mode': 'EXCEL_COM_RECALCULATED',
                        'status': 'EXCEL_RECALC_PASS' if ok else 'EXCEL_RECALC_FAILED',
                        'errors': errs,
                        'none_cached_formulas': nones,
                        'final_sha256': hashlib.sha256(src.read_bytes()).hexdigest(),
                    }
                else:
                    com_res = {
                        'executed': False,
                        'status': 'EXCEL_COM_FAILED',
                        'errors': [(cp.stderr or cp.stdout or f'rc={cp.returncode}').strip()[:300]],
                    }
            except Exception as exc:
                com_res = {'executed': False, 'status': 'EXCEL_COM_UNAVAILABLE', 'errors': [str(exc)]}

        # Always check LibreOffice if available for cross-provider parity
        from apex_platform import find_libreoffice
        lo = find_libreoffice()
        if lo:
            lo_in = tmp / f'lo_in_{src.name}'
            shutil.copyfile(src, lo_in)
            lo_out_dir = tmp / 'lo_out'
            lo_out_dir.mkdir(exist_ok=True)
            lo_prof = tmp / 'lo_prof'
            lo_prof.mkdir(exist_ok=True)
            try:
                proc = subprocess.run(
                    [lo, f'-env:UserInstallation={lo_prof.as_uri()}', '--headless', '--convert-to', 'xlsx', '--outdir', str(lo_out_dir), str(lo_in)],
                    capture_output=True, text=True, timeout=timeout_sec,
                )
                lo_out_fp = lo_out_dir / lo_in.name
                if proc.returncode == 0 and lo_out_fp.is_file():
                    lo_errs: list[str] = []
                    lo_nones: list[str] = []
                    wb_f = openpyxl.load_workbook(lo_out_fp, data_only=False)
                    wb_v = openpyxl.load_workbook(lo_out_fp, data_only=True)
                    try:
                        for sh in wb_f.sheetnames:
                            ws_f, ws_v = wb_f[sh], wb_v[sh]
                            for row in ws_f.iter_rows():
                                for cf in row:
                                    if isinstance(cf.value, str) and cf.value.startswith('='):
                                        cv = ws_v[cf.coordinate].value
                                        if cv is None:
                                            lo_nones.append(f'{sh}!{cf.coordinate}')
                                        elif EXCEL_ERROR_RE.search(str(cv)):
                                            lo_errs.append(f'{sh}!{cf.coordinate}:{cv}')
                    finally:
                        wb_f.close()
                        wb_v.close()
                    lo_res = {
                        'executed': True,
                        'evaluation_mode': 'LIBREOFFICE_RECALCULATED',
                        'status': 'EXCEL_RECALC_PASS' if (not lo_errs and not lo_nones) else 'EXCEL_RECALC_FAILED',
                        'errors': lo_errs,
                        'none_cached_formulas': lo_nones,
                    }
                else:
                    lo_res = {'executed': False, 'status': 'LIBREOFFICE_RECALC_FAILED', 'errors': [f'rc={proc.returncode}']}
            except Exception as exc:
                lo_res = {'executed': False, 'status': 'LIBREOFFICE_UNAVAILABLE', 'errors': [str(exc)]}

    if com_res.get('executed'):
        primary = dict(com_res)
    elif lo_res.get('executed'):
        primary = dict(lo_res)
    else:
        primary = {'executed': False, 'evaluation_mode': 'STATIC_AST_AUDITED', 'status': 'RECALC_UNAVAILABLE', 'errors': com_res.get('errors', []) + lo_res.get('errors', [])}

    primary['com_provider'] = com_res
    primary['libreoffice_provider'] = lo_res
    primary['files'] = [src.name]
    return primary
