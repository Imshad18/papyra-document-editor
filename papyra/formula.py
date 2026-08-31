"""Spreadsheet formula engine: tokenizer, parser, evaluator.

Supports A1-style references, ranges, cross-sheet references, the usual
operators and ~90 worksheet functions.  Values are plain Python objects;
errors are represented by ``ExcelError`` instances so they propagate the
way spreadsheet #VALUE!/#DIV/0! errors do.
"""
from __future__ import annotations

import datetime as _dt
import math
import random
import re
import statistics

MAX_ROWS = 16384
MAX_COLS = 256


class ExcelError(Exception):
    def __init__(self, text: str = "#VALUE!"):
        super().__init__(text)
        self.text = text

    def __str__(self):
        return self.text

    def __repr__(self):
        return self.text


ERR_VALUE = "#VALUE!"
ERR_DIV0 = "#DIV/0!"
ERR_REF = "#REF!"
ERR_NAME = "#NAME?"
ERR_NA = "#N/A"
ERR_NUM = "#NUM!"
ERR_CIRC = "#CIRC!"


# --------------------------------------------------------------------------
# cell address helpers
# --------------------------------------------------------------------------
def col_to_name(col: int) -> str:
    """0-based column index -> 'A', 'B', ... 'AA'."""
    name = ""
    col += 1
    while col > 0:
        col, rem = divmod(col - 1, 26)
        name = chr(65 + rem) + name
    return name


def name_to_col(name: str) -> int:
    col = 0
    for ch in name.upper():
        col = col * 26 + (ord(ch) - 64)
    return col - 1


def cell_name(row: int, col: int) -> str:
    return f"{col_to_name(col)}{row + 1}"


_A1_RE = re.compile(r"^\$?([A-Za-z]{1,3})\$?(\d{1,7})$")


def parse_a1(text: str):
    m = _A1_RE.match(text.strip())
    if not m:
        return None
    return int(m.group(2)) - 1, name_to_col(m.group(1))


# --------------------------------------------------------------------------
# tokenizer
# --------------------------------------------------------------------------
TOK_NUM, TOK_STR, TOK_REF, TOK_RANGE, TOK_FUNC, TOK_OP, TOK_LP, TOK_RP, TOK_SEP, TOK_BOOL = range(10)

_TOKEN_RE = re.compile(
    r"""
    (?P<ws>\s+)
  | (?P<str>"(?:[^"]|"")*")
  | (?P<range>(?:'[^']+'|[A-Za-z_][A-Za-z0-9_. ]*)?!?\$?[A-Za-z]{1,3}\$?\d{1,7}\s*:\s*\$?[A-Za-z]{1,3}\$?\d{1,7})
  | (?P<colrange>(?:'[^']+'|[A-Za-z_][A-Za-z0-9_. ]*)?!?\$?[A-Za-z]{1,3}\s*:\s*\$?[A-Za-z]{1,3}(?![A-Za-z0-9]))
  | (?P<sheetref>(?:'[^']+'|[A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Za-z]{1,3}\$?\d{1,7})
  | (?P<func>[A-Za-z_][A-Za-z0-9_.]*\s*(?=\())
  | (?P<ref>\$?[A-Za-z]{1,3}\$?\d{1,7}(?![A-Za-z0-9_]))
  | (?P<bool>\b(?:TRUE|FALSE)\b)
  | (?P<name>[A-Za-z_][A-Za-z0-9_.]*)
  | (?P<num>\d+\.?\d*(?:[eE][-+]?\d+)?|\.\d+(?:[eE][-+]?\d+)?)
  | (?P<op><>|<=|>=|[-+*/^&<>=%])
  | (?P<lp>\()
  | (?P<rp>\))
  | (?P<sep>[,;])
    """,
    re.VERBOSE | re.IGNORECASE,
)


class Token:
    __slots__ = ("kind", "value")

    def __init__(self, kind, value):
        self.kind = kind
        self.value = value

    def __repr__(self):
        return f"Token({self.kind},{self.value!r})"


def tokenize(src: str):
    tokens = []
    pos = 0
    n = len(src)
    while pos < n:
        m = _TOKEN_RE.match(src, pos)
        if not m:
            raise ExcelError(ERR_NAME)
        pos = m.end()
        kind = m.lastgroup
        text = m.group()
        if kind == "ws":
            continue
        if kind == "str":
            tokens.append(Token(TOK_STR, text[1:-1].replace('""', '"')))
        elif kind in ("range", "colrange"):
            tokens.append(Token(TOK_RANGE, text.replace(" ", "")))
        elif kind == "sheetref":
            tokens.append(Token(TOK_REF, text))
        elif kind == "func":
            tokens.append(Token(TOK_FUNC, text.strip().upper()))
        elif kind == "ref":
            tokens.append(Token(TOK_REF, text))
        elif kind == "bool":
            tokens.append(Token(TOK_BOOL, text.upper() == "TRUE"))
        elif kind == "name":
            # a bare name that is not a function call - treat as #NAME?
            tokens.append(Token(TOK_FUNC, "__NAME__"))
        elif kind == "num":
            tokens.append(Token(TOK_NUM, float(text)))
        elif kind == "op":
            tokens.append(Token(TOK_OP, text))
        elif kind == "lp":
            tokens.append(Token(TOK_LP, "("))
        elif kind == "rp":
            tokens.append(Token(TOK_RP, ")"))
        elif kind == "sep":
            tokens.append(Token(TOK_SEP, ","))
    return tokens


# --------------------------------------------------------------------------
# AST
# --------------------------------------------------------------------------
class Node:
    pass


class Const(Node):
    def __init__(self, v):
        self.v = v


class Ref(Node):
    def __init__(self, sheet, row, col):
        self.sheet, self.row, self.col = sheet, row, col


class RangeRef(Node):
    def __init__(self, sheet, r1, c1, r2, c2):
        self.sheet = sheet
        self.r1, self.c1, self.r2, self.c2 = r1, c1, r2, c2


class BinOp(Node):
    def __init__(self, op, left, right):
        self.op, self.left, self.right = op, left, right


class UnaryOp(Node):
    def __init__(self, op, operand):
        self.op, self.operand = op, operand


class FuncCall(Node):
    def __init__(self, name, args):
        self.name, self.args = name, args


def _split_sheet(text: str):
    if "!" in text:
        sheet, rest = text.rsplit("!", 1)
        sheet = sheet.strip()
        if sheet.startswith("'") and sheet.endswith("'"):
            sheet = sheet[1:-1]
        return sheet or None, rest
    return None, text


class Parser:
    """Recursive-descent parser producing the AST above."""

    def __init__(self, tokens):
        self.toks = tokens
        self.i = 0

    def peek(self):
        return self.toks[self.i] if self.i < len(self.toks) else None

    def next(self):
        t = self.peek()
        if t is not None:
            self.i += 1
        return t

    def parse(self):
        node = self.parse_compare()
        if self.peek() is not None:
            raise ExcelError(ERR_VALUE)
        return node

    def parse_compare(self):
        node = self.parse_concat()
        while True:
            t = self.peek()
            if t and t.kind == TOK_OP and t.value in ("=", "<", ">", "<=", ">=", "<>"):
                self.next()
                node = BinOp(t.value, node, self.parse_concat())
            else:
                return node

    def parse_concat(self):
        node = self.parse_add()
        while True:
            t = self.peek()
            if t and t.kind == TOK_OP and t.value == "&":
                self.next()
                node = BinOp("&", node, self.parse_add())
            else:
                return node

    def parse_add(self):
        node = self.parse_mul()
        while True:
            t = self.peek()
            if t and t.kind == TOK_OP and t.value in ("+", "-"):
                self.next()
                node = BinOp(t.value, node, self.parse_mul())
            else:
                return node

    def parse_mul(self):
        node = self.parse_pow()
        while True:
            t = self.peek()
            if t and t.kind == TOK_OP and t.value in ("*", "/"):
                self.next()
                node = BinOp(t.value, node, self.parse_pow())
            else:
                return node

    def parse_pow(self):
        node = self.parse_unary()
        t = self.peek()
        if t and t.kind == TOK_OP and t.value == "^":
            self.next()
            return BinOp("^", node, self.parse_pow())
        return node

    def parse_unary(self):
        t = self.peek()
        if t and t.kind == TOK_OP and t.value in ("-", "+"):
            self.next()
            return UnaryOp(t.value, self.parse_unary())
        return self.parse_postfix()

    def parse_postfix(self):
        node = self.parse_atom()
        t = self.peek()
        if t and t.kind == TOK_OP and t.value == "%":
            self.next()
            return UnaryOp("%", node)
        return node

    def parse_atom(self):
        t = self.next()
        if t is None:
            raise ExcelError(ERR_VALUE)
        if t.kind == TOK_NUM:
            return Const(t.value)
        if t.kind == TOK_STR:
            return Const(t.value)
        if t.kind == TOK_BOOL:
            return Const(t.value)
        if t.kind == TOK_REF:
            sheet, a1 = _split_sheet(t.value)
            rc = parse_a1(a1)
            if rc is None:
                raise ExcelError(ERR_REF)
            return Ref(sheet, rc[0], rc[1])
        if t.kind == TOK_RANGE:
            sheet, rest = _split_sheet(t.value)
            a, b = rest.split(":")
            if parse_a1(a) is None:  # whole-column range like A:C
                c1, c2 = name_to_col(a.replace("$", "")), name_to_col(b.replace("$", ""))
                return RangeRef(sheet, 0, min(c1, c2), MAX_ROWS - 1, max(c1, c2))
            r1, c1 = parse_a1(a)
            r2, c2 = parse_a1(b)
            return RangeRef(sheet, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2))
        if t.kind == TOK_FUNC:
            name = t.value
            if name == "__NAME__":
                raise ExcelError(ERR_NAME)
            if self.peek() is None or self.peek().kind != TOK_LP:
                raise ExcelError(ERR_NAME)
            self.next()
            args = []
            if self.peek() and self.peek().kind == TOK_RP:
                self.next()
                return FuncCall(name, args)
            while True:
                args.append(self.parse_compare())
                t2 = self.next()
                if t2 is None:
                    raise ExcelError(ERR_VALUE)
                if t2.kind == TOK_RP:
                    break
                if t2.kind != TOK_SEP:
                    raise ExcelError(ERR_VALUE)
            return FuncCall(name, args)
        if t.kind == TOK_LP:
            node = self.parse_compare()
            t2 = self.next()
            if t2 is None or t2.kind != TOK_RP:
                raise ExcelError(ERR_VALUE)
            return node
        raise ExcelError(ERR_VALUE)


def parse_formula(src: str) -> Node:
    return Parser(tokenize(src)).parse()


# --------------------------------------------------------------------------
# coercion helpers
# --------------------------------------------------------------------------
def to_number(v):
    if v is None or v == "":
        return 0.0
    if isinstance(v, ExcelError):
        raise v
    if isinstance(v, bool):
        return 1.0 if v else 0.0
    if isinstance(v, (int, float)):
        return float(v)
    if isinstance(v, _dt.datetime):
        return (v - _dt.datetime(1899, 12, 30)).days
    if isinstance(v, str):
        s = v.strip().replace(",", "")
        if s.endswith("%"):
            try:
                return float(s[:-1]) / 100.0
            except ValueError:
                raise ExcelError(ERR_VALUE)
        try:
            return float(s)
        except ValueError:
            raise ExcelError(ERR_VALUE)
    raise ExcelError(ERR_VALUE)


def to_text(v):
    if v is None:
        return ""
    if isinstance(v, ExcelError):
        raise v
    if isinstance(v, bool):
        return "TRUE" if v else "FALSE"
    if isinstance(v, float):
        if v == int(v) and abs(v) < 1e15:
            return str(int(v))
        return repr(round(v, 10))
    return str(v)


def to_bool(v):
    if isinstance(v, ExcelError):
        raise v
    if isinstance(v, bool):
        return v
    if v is None or v == "":
        return False
    if isinstance(v, (int, float)):
        return v != 0
    if isinstance(v, str):
        u = v.strip().upper()
        if u == "TRUE":
            return True
        if u == "FALSE":
            return False
        raise ExcelError(ERR_VALUE)
    return bool(v)


def flatten(args):
    """Flatten evaluated arguments (scalars and 2-D range lists) into a list."""
    out = []
    for a in args:
        if isinstance(a, list):
            for row in a:
                if isinstance(row, list):
                    out.extend(row)
                else:
                    out.append(row)
        else:
            out.append(a)
    return out


def numbers(args, blanks=False):
    """Numeric values only - text and blanks skipped, as SUM is defined."""
    out = []
    for v in flatten(args):
        if isinstance(v, ExcelError):
            raise v
        if isinstance(v, bool):
            out.append(1.0 if v else 0.0)
        elif isinstance(v, (int, float)):
            out.append(float(v))
        elif isinstance(v, str) and v.strip():
            try:
                out.append(float(v.strip()))
            except ValueError:
                pass
        elif blanks and (v is None or v == ""):
            out.append(0.0)
    return out


# --------------------------------------------------------------------------
# criteria matching (COUNTIF / SUMIF family)
# --------------------------------------------------------------------------
_CRIT_RE = re.compile(r"^(<>|<=|>=|<|>|=)?(.*)$", re.DOTALL)


def _wildcard_to_re(pattern: str):
    out = []
    for ch in pattern:
        if ch == "*":
            out.append(".*")
        elif ch == "?":
            out.append(".")
        else:
            out.append(re.escape(ch))
    return re.compile("^" + "".join(out) + "$", re.IGNORECASE)


def match_criteria(value, criterion):
    if isinstance(criterion, ExcelError):
        raise criterion
    if isinstance(criterion, (int, float)) and not isinstance(criterion, bool):
        try:
            return to_number(value) == float(criterion)
        except ExcelError:
            return False
    text = to_text(criterion)
    m = _CRIT_RE.match(text)
    op, rhs = m.group(1) or "=", m.group(2)
    try:
        rhs_num = float(rhs)
        is_num = True
    except ValueError:
        rhs_num, is_num = None, False

    if is_num:
        try:
            lhs = to_number(value) if value not in (None, "") else None
        except ExcelError:
            return False
        if lhs is None:
            return False
        return {
            "=": lhs == rhs_num, "<>": lhs != rhs_num, "<": lhs < rhs_num,
            ">": lhs > rhs_num, "<=": lhs <= rhs_num, ">=": lhs >= rhs_num,
        }[op]

    lhs_t = to_text(value).upper()
    rhs_t = rhs.upper()
    if op in ("=", "<>"):
        if rhs == "":
            hit = value in (None, "")
        elif "*" in rhs or "?" in rhs:
            hit = bool(_wildcard_to_re(rhs).match(to_text(value)))
        else:
            hit = lhs_t == rhs_t
        return hit if op == "=" else not hit
    return {"<": lhs_t < rhs_t, ">": lhs_t > rhs_t,
            "<=": lhs_t <= rhs_t, ">=": lhs_t >= rhs_t}[op]


# --------------------------------------------------------------------------
# function library
# --------------------------------------------------------------------------
FUNCTIONS = {}


def fn(name, lazy=False):
    def deco(f):
        f.lazy = lazy
        FUNCTIONS[name] = f
        return f
    return deco


def _serial_to_date(n):
    return _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(n))


def _as_date(v):
    if isinstance(v, _dt.datetime):
        return v
    if isinstance(v, _dt.date):
        return _dt.datetime(v.year, v.month, v.day)
    if isinstance(v, str):
        for f in ("%Y-%m-%d", "%d/%m/%Y", "%m/%d/%Y", "%d-%b-%Y", "%Y/%m/%d"):
            try:
                return _dt.datetime.strptime(v.strip(), f)
            except ValueError:
                continue
    return _serial_to_date(to_number(v))


# --- math -----------------------------------------------------------------
fn("SUM")(lambda ctx, *a: sum(numbers(a)))
fn("PRODUCT")(lambda ctx, *a: math.prod(numbers(a)) if numbers(a) else 0.0)
fn("ABS")(lambda ctx, x: abs(to_number(x)))
fn("SIGN")(lambda ctx, x: float((to_number(x) > 0) - (to_number(x) < 0)))
fn("INT")(lambda ctx, x: float(math.floor(to_number(x))))
fn("PI")(lambda ctx: math.pi)
fn("EXP")(lambda ctx, x: math.exp(to_number(x)))
fn("SIN")(lambda ctx, x: math.sin(to_number(x)))
fn("COS")(lambda ctx, x: math.cos(to_number(x)))
fn("TAN")(lambda ctx, x: math.tan(to_number(x)))
fn("ATAN")(lambda ctx, x: math.atan(to_number(x)))
fn("ATAN2")(lambda ctx, x, y: math.atan2(to_number(y), to_number(x)))
fn("DEGREES")(lambda ctx, x: math.degrees(to_number(x)))
fn("RADIANS")(lambda ctx, x: math.radians(to_number(x)))
fn("RAND")(lambda ctx: random.random())
fn("TRUNC")(lambda ctx, x, d=0: float(math.trunc(to_number(x) * 10 ** int(to_number(d))) / 10 ** int(to_number(d))))


@fn("SQRT")
def _sqrt(ctx, x):
    n = to_number(x)
    if n < 0:
        raise ExcelError(ERR_NUM)
    return math.sqrt(n)


@fn("POWER")
def _power(ctx, x, y):
    try:
        return float(to_number(x) ** to_number(y))
    except (OverflowError, ValueError):
        raise ExcelError(ERR_NUM)


@fn("MOD")
def _mod(ctx, a, b):
    d = to_number(b)
    if d == 0:
        raise ExcelError(ERR_DIV0)
    return math.fmod(to_number(a), d) + (d if math.fmod(to_number(a), d) * d < 0 else 0)


@fn("ROUND")
def _round(ctx, x, d=0):
    n, dd = to_number(x), int(to_number(d))
    f = 10 ** dd
    return math.floor(abs(n) * f + 0.5) / f * (1 if n >= 0 else -1)


@fn("ROUNDUP")
def _roundup(ctx, x, d=0):
    n, f = to_number(x), 10 ** int(to_number(d))
    return math.ceil(abs(n) * f) / f * (1 if n >= 0 else -1)


@fn("ROUNDDOWN")
def _rounddown(ctx, x, d=0):
    n, f = to_number(x), 10 ** int(to_number(d))
    return math.floor(abs(n) * f) / f * (1 if n >= 0 else -1)


@fn("CEILING")
def _ceiling(ctx, x, sig=1):
    s = to_number(sig)
    if s == 0:
        return 0.0
    return math.ceil(to_number(x) / s) * s


@fn("FLOOR")
def _floor(ctx, x, sig=1):
    s = to_number(sig)
    if s == 0:
        raise ExcelError(ERR_DIV0)
    return math.floor(to_number(x) / s) * s


@fn("LN")
def _ln(ctx, x):
    n = to_number(x)
    if n <= 0:
        raise ExcelError(ERR_NUM)
    return math.log(n)


@fn("LOG")
def _log(ctx, x, base=10):
    n, b = to_number(x), to_number(base)
    if n <= 0 or b <= 0:
        raise ExcelError(ERR_NUM)
    return math.log(n, b)


@fn("LOG10")
def _log10(ctx, x):
    n = to_number(x)
    if n <= 0:
        raise ExcelError(ERR_NUM)
    return math.log10(n)


@fn("RANDBETWEEN")
def _randbetween(ctx, lo, hi):
    return float(random.randint(int(to_number(lo)), int(to_number(hi))))


@fn("SUMPRODUCT")
def _sumproduct(ctx, *args):
    cols = [numbers([a], blanks=True) for a in args]
    if not cols:
        return 0.0
    n = min(len(c) for c in cols)
    return sum(math.prod(c[i] for c in cols) for i in range(n))


@fn("SUMSQ")
def _sumsq(ctx, *a):
    return sum(v * v for v in numbers(a))


# --- statistics -----------------------------------------------------------
@fn("AVERAGE")
def _average(ctx, *a):
    vals = numbers(a)
    if not vals:
        raise ExcelError(ERR_DIV0)
    return sum(vals) / len(vals)


@fn("MEDIAN")
def _median(ctx, *a):
    vals = numbers(a)
    if not vals:
        raise ExcelError(ERR_NUM)
    return statistics.median(vals)


@fn("MODE")
def _mode(ctx, *a):
    vals = numbers(a)
    if not vals:
        raise ExcelError(ERR_NA)
    try:
        return statistics.mode(vals)
    except statistics.StatisticsError:
        raise ExcelError(ERR_NA)


@fn("MIN")
def _min(ctx, *a):
    vals = numbers(a)
    return min(vals) if vals else 0.0


@fn("MAX")
def _max(ctx, *a):
    vals = numbers(a)
    return max(vals) if vals else 0.0


@fn("COUNT")
def _count(ctx, *a):
    return float(len(numbers(a)))


@fn("COUNTA")
def _counta(ctx, *a):
    return float(sum(1 for v in flatten(a) if v not in (None, "")))


@fn("COUNTBLANK")
def _countblank(ctx, *a):
    return float(sum(1 for v in flatten(a) if v in (None, "")))


@fn("STDEV")
def _stdev(ctx, *a):
    vals = numbers(a)
    if len(vals) < 2:
        raise ExcelError(ERR_DIV0)
    return statistics.stdev(vals)


@fn("STDEVP")
def _stdevp(ctx, *a):
    vals = numbers(a)
    if not vals:
        raise ExcelError(ERR_DIV0)
    return statistics.pstdev(vals)


@fn("VAR")
def _var(ctx, *a):
    vals = numbers(a)
    if len(vals) < 2:
        raise ExcelError(ERR_DIV0)
    return statistics.variance(vals)


@fn("VARP")
def _varp(ctx, *a):
    vals = numbers(a)
    if not vals:
        raise ExcelError(ERR_DIV0)
    return statistics.pvariance(vals)


@fn("LARGE")
def _large(ctx, arr, k):
    vals = sorted(numbers([arr]), reverse=True)
    i = int(to_number(k)) - 1
    if i < 0 or i >= len(vals):
        raise ExcelError(ERR_NUM)
    return vals[i]


@fn("SMALL")
def _small(ctx, arr, k):
    vals = sorted(numbers([arr]))
    i = int(to_number(k)) - 1
    if i < 0 or i >= len(vals):
        raise ExcelError(ERR_NUM)
    return vals[i]


@fn("RANK")
def _rank(ctx, x, arr, order=0):
    vals = sorted(numbers([arr]), reverse=not to_bool(order) if order != 0 else True)
    n = to_number(x)
    for i, v in enumerate(vals):
        if v == n:
            return float(i + 1)
    raise ExcelError(ERR_NA)


# --- conditional aggregates ----------------------------------------------
def _pairs_ok(rng, crit):
    cells = flatten([rng])
    return [match_criteria(c, crit) for c in cells], cells


@fn("COUNTIF")
def _countif(ctx, rng, crit):
    hits, _ = _pairs_ok(rng, crit)
    return float(sum(hits))


@fn("SUMIF")
def _sumif(ctx, rng, crit, sum_range=None):
    hits, cells = _pairs_ok(rng, crit)
    target = flatten([sum_range]) if sum_range is not None else cells
    total = 0.0
    for i, ok in enumerate(hits):
        if ok and i < len(target):
            try:
                total += to_number(target[i])
            except ExcelError:
                pass
    return total


@fn("AVERAGEIF")
def _averageif(ctx, rng, crit, avg_range=None):
    hits, cells = _pairs_ok(rng, crit)
    target = flatten([avg_range]) if avg_range is not None else cells
    vals = []
    for i, ok in enumerate(hits):
        if ok and i < len(target) and target[i] not in (None, ""):
            try:
                vals.append(to_number(target[i]))
            except ExcelError:
                pass
    if not vals:
        raise ExcelError(ERR_DIV0)
    return sum(vals) / len(vals)


def _multi_hits(pairs):
    """pairs = [(range, criterion), ...] -> list of booleans."""
    lists = [(flatten([r]), c) for r, c in pairs]
    n = min(len(l) for l, _ in lists)
    return [all(match_criteria(l[i], c) for l, c in lists) for i in range(n)], n


@fn("COUNTIFS")
def _countifs(ctx, *args):
    if len(args) % 2:
        raise ExcelError(ERR_VALUE)
    hits, _ = _multi_hits(list(zip(args[::2], args[1::2])))
    return float(sum(hits))


@fn("SUMIFS")
def _sumifs(ctx, sum_range, *args):
    hits, n = _multi_hits(list(zip(args[::2], args[1::2])))
    target = flatten([sum_range])
    total = 0.0
    for i in range(min(n, len(target))):
        if hits[i]:
            try:
                total += to_number(target[i])
            except ExcelError:
                pass
    return total


@fn("AVERAGEIFS")
def _averageifs(ctx, avg_range, *args):
    hits, n = _multi_hits(list(zip(args[::2], args[1::2])))
    target = flatten([avg_range])
    vals = [to_number(target[i]) for i in range(min(n, len(target)))
            if hits[i] and target[i] not in (None, "")]
    if not vals:
        raise ExcelError(ERR_DIV0)
    return sum(vals) / len(vals)


@fn("MAXIFS")
def _maxifs(ctx, max_range, *args):
    hits, n = _multi_hits(list(zip(args[::2], args[1::2])))
    target = flatten([max_range])
    vals = [to_number(target[i]) for i in range(min(n, len(target)))
            if hits[i] and target[i] not in (None, "")]
    return max(vals) if vals else 0.0


@fn("MINIFS")
def _minifs(ctx, min_range, *args):
    hits, n = _multi_hits(list(zip(args[::2], args[1::2])))
    target = flatten([min_range])
    vals = [to_number(target[i]) for i in range(min(n, len(target)))
            if hits[i] and target[i] not in (None, "")]
    return min(vals) if vals else 0.0


# --- logical --------------------------------------------------------------
@fn("IF", lazy=True)
def _if(ctx, args):
    cond = to_bool(ctx.eval(args[0]))
    if cond:
        return ctx.eval(args[1]) if len(args) > 1 else True
    return ctx.eval(args[2]) if len(args) > 2 else False


@fn("IFERROR", lazy=True)
def _iferror(ctx, args):
    try:
        v = ctx.eval(args[0])
        if isinstance(v, ExcelError):
            raise v
        return v
    except ExcelError:
        return ctx.eval(args[1]) if len(args) > 1 else ""


@fn("IFNA", lazy=True)
def _ifna(ctx, args):
    try:
        return ctx.eval(args[0])
    except ExcelError as e:
        if e.text == ERR_NA:
            return ctx.eval(args[1])
        raise


@fn("IFS", lazy=True)
def _ifs(ctx, args):
    for i in range(0, len(args) - 1, 2):
        if to_bool(ctx.eval(args[i])):
            return ctx.eval(args[i + 1])
    raise ExcelError(ERR_NA)


@fn("AND")
def _and(ctx, *a):
    vals = [v for v in flatten(a) if v not in (None, "")]
    return all(to_bool(v) for v in vals) if vals else True


@fn("OR")
def _or(ctx, *a):
    vals = [v for v in flatten(a) if v not in (None, "")]
    return any(to_bool(v) for v in vals)


@fn("XOR")
def _xor(ctx, *a):
    return sum(1 for v in flatten(a) if v not in (None, "") and to_bool(v)) % 2 == 1


fn("NOT")(lambda ctx, x: not to_bool(x))
fn("TRUE")(lambda ctx: True)
fn("FALSE")(lambda ctx: False)
fn("NA")(lambda ctx: (_ for _ in ()).throw(ExcelError(ERR_NA)))


@fn("SWITCH", lazy=True)
def _switch(ctx, args):
    target = ctx.eval(args[0])
    i = 1
    while i + 1 < len(args):
        if to_text(ctx.eval(args[i])) == to_text(target):
            return ctx.eval(args[i + 1])
        i += 2
    return ctx.eval(args[i]) if i < len(args) else ExcelError(ERR_NA)


# --- information ----------------------------------------------------------
fn("ISBLANK")(lambda ctx, v: v in (None, ""))
fn("ISNUMBER")(lambda ctx, v: isinstance(v, (int, float)) and not isinstance(v, bool))
fn("ISTEXT")(lambda ctx, v: isinstance(v, str) and v != "")
fn("ISLOGICAL")(lambda ctx, v: isinstance(v, bool))


@fn("ISERROR", lazy=True)
def _iserror(ctx, args):
    try:
        return isinstance(ctx.eval(args[0]), ExcelError)
    except ExcelError:
        return True


@fn("ISERR", lazy=True)
def _iserr(ctx, args):
    try:
        v = ctx.eval(args[0])
        return isinstance(v, ExcelError) and v.text != ERR_NA
    except ExcelError as e:
        return e.text != ERR_NA


# --- text -----------------------------------------------------------------
fn("LEN")(lambda ctx, v: float(len(to_text(v))))
fn("UPPER")(lambda ctx, v: to_text(v).upper())
fn("LOWER")(lambda ctx, v: to_text(v).lower())
fn("PROPER")(lambda ctx, v: to_text(v).title())
fn("TRIM")(lambda ctx, v: " ".join(to_text(v).split()))
fn("LEFT")(lambda ctx, v, n=1: to_text(v)[: max(0, int(to_number(n)))])
fn("CHAR")(lambda ctx, n: chr(int(to_number(n))))
fn("CODE")(lambda ctx, v: float(ord(to_text(v)[0])) if to_text(v) else 0.0)
fn("VALUE")(lambda ctx, v: to_number(v))
fn("T")(lambda ctx, v: v if isinstance(v, str) else "")
fn("REPT")(lambda ctx, v, n: to_text(v) * max(0, int(to_number(n))))


@fn("RIGHT")
def _right(ctx, v, n=1):
    k = max(0, int(to_number(n)))
    return to_text(v)[-k:] if k else ""


@fn("MID")
def _mid(ctx, v, start, n):
    s = to_text(v)
    i = int(to_number(start)) - 1
    if i < 0:
        raise ExcelError(ERR_VALUE)
    return s[i: i + max(0, int(to_number(n)))]


@fn("CONCAT")
def _concat(ctx, *a):
    return "".join(to_text(v) for v in flatten(a) if v is not None)


FUNCTIONS["CONCATENATE"] = FUNCTIONS["CONCAT"]


@fn("TEXTJOIN")
def _textjoin(ctx, delim, ignore_empty, *a):
    sep = to_text(delim)
    vals = flatten(a)
    if to_bool(ignore_empty):
        vals = [v for v in vals if v not in (None, "")]
    return sep.join(to_text(v) for v in vals)


@fn("FIND")
def _find(ctx, needle, hay, start=1):
    i = to_text(hay).find(to_text(needle), int(to_number(start)) - 1)
    if i < 0:
        raise ExcelError(ERR_VALUE)
    return float(i + 1)


@fn("SEARCH")
def _search(ctx, needle, hay, start=1):
    i = to_text(hay).upper().find(to_text(needle).upper(), int(to_number(start)) - 1)
    if i < 0:
        raise ExcelError(ERR_VALUE)
    return float(i + 1)


@fn("SUBSTITUTE")
def _substitute(ctx, text, old, new, instance=None):
    s, o, n = to_text(text), to_text(old), to_text(new)
    if instance is None:
        return s.replace(o, n)
    k = int(to_number(instance))
    parts = s.split(o)
    if k < 1 or k >= len(parts):
        return s
    return o.join(parts[:k]) + n + o.join(parts[k:])


@fn("REPLACE")
def _replace(ctx, text, start, n, new):
    s = to_text(text)
    i = int(to_number(start)) - 1
    k = int(to_number(n))
    return s[:i] + to_text(new) + s[i + k:]


@fn("TEXT")
def _text(ctx, v, fmt):
    from .numfmt import format_value  # local import: avoids a cycle
    return format_value(v, to_text(fmt))


# --- date & time ----------------------------------------------------------
@fn("TODAY")
def _today(ctx):
    return _dt.datetime.combine(_dt.date.today(), _dt.time())


fn("NOW")(lambda ctx: _dt.datetime.now())
fn("YEAR")(lambda ctx, v: float(_as_date(v).year))
fn("MONTH")(lambda ctx, v: float(_as_date(v).month))
fn("DAY")(lambda ctx, v: float(_as_date(v).day))
fn("HOUR")(lambda ctx, v: float(_as_date(v).hour))
fn("MINUTE")(lambda ctx, v: float(_as_date(v).minute))
fn("SECOND")(lambda ctx, v: float(_as_date(v).second))
fn("WEEKDAY")(lambda ctx, v, t=1: float((_as_date(v).weekday() + 1) % 7 + 1))


@fn("DATE")
def _date(ctx, y, m, d):
    yy, mm, dd = int(to_number(y)), int(to_number(m)), int(to_number(d))
    base = _dt.datetime(yy, 1, 1) + _dt.timedelta(days=dd - 1)
    month_off = mm - 1
    yy2, mm2 = yy + month_off // 12, month_off % 12 + 1
    try:
        return _dt.datetime(yy2, mm2, 1) + _dt.timedelta(days=dd - 1)
    except ValueError:
        raise ExcelError(ERR_NUM)


@fn("DATEDIF")
def _datedif(ctx, start, end, unit):
    a, b = _as_date(start), _as_date(end)
    u = to_text(unit).upper()
    if u == "D":
        return float((b - a).days)
    if u == "M":
        return float((b.year - a.year) * 12 + b.month - a.month - (1 if b.day < a.day else 0))
    if u == "Y":
        return float(b.year - a.year - (1 if (b.month, b.day) < (a.month, a.day) else 0))
    raise ExcelError(ERR_NUM)


@fn("EDATE")
def _edate(ctx, start, months):
    d = _as_date(start)
    total = d.year * 12 + d.month - 1 + int(to_number(months))
    y, m = divmod(total, 12)
    m += 1
    day = min(d.day, [31, 29 if y % 4 == 0 and (y % 100 or y % 400 == 0) else 28,
                      31, 30, 31, 30, 31, 31, 30, 31, 30, 31][m - 1])
    return _dt.datetime(y, m, day)


@fn("DAYS")
def _days(ctx, end, start):
    return float((_as_date(end) - _as_date(start)).days)


# --- lookup ---------------------------------------------------------------
def _as_matrix(v):
    if isinstance(v, list):
        return v if v and isinstance(v[0], list) else [[x] for x in v]
    return [[v]]


@fn("VLOOKUP")
def _vlookup(ctx, key, table, col_index, approx=True):
    mat = _as_matrix(table)
    ci = int(to_number(col_index)) - 1
    if ci < 0:
        raise ExcelError(ERR_VALUE)
    exact = not to_bool(approx) if approx is not True else False
    best = None
    for row in mat:
        if not row:
            continue
        cell = row[0]
        if exact or isinstance(key, str):
            if to_text(cell).upper() == to_text(key).upper():
                if ci >= len(row):
                    raise ExcelError(ERR_REF)
                return row[ci]
        else:
            try:
                if to_number(cell) <= to_number(key):
                    best = row
                else:
                    break
            except ExcelError:
                continue
    if not exact and best is not None:
        if ci >= len(best):
            raise ExcelError(ERR_REF)
        return best[ci]
    raise ExcelError(ERR_NA)


@fn("HLOOKUP")
def _hlookup(ctx, key, table, row_index, approx=True):
    mat = _as_matrix(table)
    ri = int(to_number(row_index)) - 1
    if not mat or ri < 0 or ri >= len(mat):
        raise ExcelError(ERR_REF)
    header = mat[0]
    for j, cell in enumerate(header):
        if to_text(cell).upper() == to_text(key).upper():
            return mat[ri][j]
    raise ExcelError(ERR_NA)


@fn("MATCH")
def _match(ctx, key, arr, kind=1):
    vals = flatten([arr])
    k = int(to_number(kind))
    if k == 0:
        for i, v in enumerate(vals):
            if to_text(v).upper() == to_text(key).upper():
                return float(i + 1)
        raise ExcelError(ERR_NA)
    best = None
    for i, v in enumerate(vals):
        try:
            n = to_number(v)
        except ExcelError:
            continue
        t = to_number(key)
        if (k == 1 and n <= t) or (k == -1 and n >= t):
            best = i + 1
    if best is None:
        raise ExcelError(ERR_NA)
    return float(best)


@fn("INDEX")
def _index(ctx, arr, row_num, col_num=None):
    mat = _as_matrix(arr)
    r = int(to_number(row_num))
    if col_num is None:
        if len(mat) == 1:
            row = mat[0]
            if 1 <= r <= len(row):
                return row[r - 1]
            raise ExcelError(ERR_REF)
        c = 1
    else:
        c = int(to_number(col_num))
    if r == 0 and len(mat) == 1:
        r = 1
    if not (1 <= r <= len(mat)) or not (1 <= c <= len(mat[r - 1])):
        raise ExcelError(ERR_REF)
    return mat[r - 1][c - 1]


@fn("XLOOKUP")
def _xlookup(ctx, key, lookup_arr, return_arr, if_not_found=None):
    look = flatten([lookup_arr])
    ret = flatten([return_arr])
    for i, v in enumerate(look):
        if to_text(v).upper() == to_text(key).upper():
            if i < len(ret):
                return ret[i]
            raise ExcelError(ERR_REF)
    if if_not_found is not None:
        return if_not_found
    raise ExcelError(ERR_NA)


fn("ROWS")(lambda ctx, a: float(len(_as_matrix(a))))
fn("COLUMNS")(lambda ctx, a: float(len(_as_matrix(a)[0]) if _as_matrix(a) else 0))


@fn("ROW", lazy=True)
def _row(ctx, args):
    if not args:
        return float(ctx.row + 1)
    node = args[0]
    if isinstance(node, Ref):
        return float(node.row + 1)
    if isinstance(node, RangeRef):
        return float(node.r1 + 1)
    return float(ctx.row + 1)


@fn("COLUMN", lazy=True)
def _column(ctx, args):
    if not args:
        return float(ctx.col + 1)
    node = args[0]
    if isinstance(node, Ref):
        return float(node.col + 1)
    if isinstance(node, RangeRef):
        return float(node.c1 + 1)
    return float(ctx.col + 1)


# --- financial ------------------------------------------------------------
@fn("PMT")
def _pmt(ctx, rate, nper, pv, fv=0, typ=0):
    r, n, p, f = to_number(rate), to_number(nper), to_number(pv), to_number(fv)
    if n == 0:
        raise ExcelError(ERR_NUM)
    if r == 0:
        return -(p + f) / n
    t = to_number(typ)
    return -(p * (1 + r) ** n + f) * r / ((1 + r * t) * ((1 + r) ** n - 1))


@fn("FV")
def _fv(ctx, rate, nper, pmt, pv=0, typ=0):
    r, n, c, p = to_number(rate), to_number(nper), to_number(pmt), to_number(pv)
    if r == 0:
        return -(p + c * n)
    t = to_number(typ)
    return -(p * (1 + r) ** n + c * (1 + r * t) * ((1 + r) ** n - 1) / r)


@fn("PV")
def _pv(ctx, rate, nper, pmt, fv=0, typ=0):
    r, n, c, f = to_number(rate), to_number(nper), to_number(pmt), to_number(fv)
    if r == 0:
        return -(f + c * n)
    t = to_number(typ)
    return -(f + c * (1 + r * t) * ((1 + r) ** n - 1) / r) / (1 + r) ** n


@fn("NPV")
def _npv(ctx, rate, *vals):
    r = to_number(rate)
    return sum(v / (1 + r) ** (i + 1) for i, v in enumerate(numbers(vals)))


# --------------------------------------------------------------------------
# evaluator
# --------------------------------------------------------------------------
class EvalContext:
    """Bridges the AST to a workbook.

    ``resolver`` must expose ``value_at(sheet, row, col)`` returning the
    computed value of a cell (None for blanks).
    """

    def __init__(self, resolver, sheet, row, col):
        self.resolver = resolver
        self.sheet = sheet
        self.row = row
        self.col = col

    def eval(self, node):
        return evaluate(node, self)


def _range_values(node: RangeRef, ctx: EvalContext):
    sheet = node.sheet or ctx.sheet
    r2 = min(node.r2, ctx.resolver.max_row(sheet))
    c2 = min(node.c2, ctx.resolver.max_col(sheet))
    out = []
    for r in range(node.r1, max(node.r1 - 1, r2) + 1):
        row = [ctx.resolver.value_at(sheet, r, c) for c in range(node.c1, c2 + 1)]
        out.append(row)
    return out


def evaluate(node: Node, ctx: EvalContext):
    if isinstance(node, Const):
        return node.v
    if isinstance(node, Ref):
        return ctx.resolver.value_at(node.sheet or ctx.sheet, node.row, node.col)
    if isinstance(node, RangeRef):
        return _range_values(node, ctx)
    if isinstance(node, UnaryOp):
        v = evaluate(node.operand, ctx)
        if node.op == "-":
            return -to_number(v)
        if node.op == "+":
            return to_number(v)
        return to_number(v) / 100.0
    if isinstance(node, BinOp):
        return _binop(node, ctx)
    if isinstance(node, FuncCall):
        f = FUNCTIONS.get(node.name)
        if f is None:
            raise ExcelError(ERR_NAME)
        if getattr(f, "lazy", False):
            return f(ctx, node.args)
        args = [evaluate(a, ctx) for a in node.args]
        for a in args:
            if isinstance(a, ExcelError):
                raise a
        try:
            return f(ctx, *args)
        except ExcelError:
            raise
        except TypeError:
            raise ExcelError(ERR_VALUE)
        except ZeroDivisionError:
            raise ExcelError(ERR_DIV0)
        except (ValueError, OverflowError):
            raise ExcelError(ERR_NUM)
    raise ExcelError(ERR_VALUE)


def _scalar(v):
    """Ranges collapse to their first cell when used in scalar context."""
    while isinstance(v, list):
        if not v:
            return None
        v = v[0]
    return v


def _binop(node: BinOp, ctx: EvalContext):
    a = _scalar(evaluate(node.left, ctx))
    b = _scalar(evaluate(node.right, ctx))
    op = node.op
    if isinstance(a, ExcelError):
        raise a
    if isinstance(b, ExcelError):
        raise b
    if op == "&":
        return to_text(a) + to_text(b)
    if op in ("=", "<>", "<", ">", "<=", ">="):
        an, bn = None, None
        try:
            an, bn = to_number(a), to_number(b)
        except ExcelError:
            an = bn = None
        if an is None or (isinstance(a, str) and a.strip() and isinstance(b, str) and b.strip()):
            an, bn = to_text(a).upper(), to_text(b).upper()
        return {"=": an == bn, "<>": an != bn, "<": an < bn,
                ">": an > bn, "<=": an <= bn, ">=": an >= bn}[op]
    x, y = to_number(a), to_number(b)
    if op == "+":
        return x + y
    if op == "-":
        return x - y
    if op == "*":
        return x * y
    if op == "/":
        if y == 0:
            raise ExcelError(ERR_DIV0)
        return x / y
    if op == "^":
        try:
            return float(x ** y)
        except (OverflowError, ValueError):
            raise ExcelError(ERR_NUM)
    raise ExcelError(ERR_VALUE)


def function_names():
    return sorted(FUNCTIONS.keys())
