"""Number-format rendering for the spreadsheet, using standard format codes.

Supports the subset that covers the built-in formats offered in the UI:
0/#/?/./,/%/currency literals, thousands separators, negative and zero
sections, and the common date/time tokens.
"""
from __future__ import annotations

import datetime as _dt
import re

GENERAL = "General"

BUILTIN_FORMATS = [
    ("General", GENERAL),
    ("Number (1234.57)", "0.00"),
    ("Number, thousands (1,234.57)", "#,##0.00"),
    ("Integer (1,235)", "#,##0"),
    ("Currency $", '"$"#,##0.00'),
    ("Currency ₹", '"₹"#,##0.00'),
    ("Currency €", '"€"#,##0.00'),
    ("Currency £", '"£"#,##0.00'),
    ("Accounting", '"$"#,##0.00;("$"#,##0.00)'),
    ("Percent (12.35%)", "0.00%"),
    ("Percent, whole (12%)", "0%"),
    ("Scientific (1.23E+03)", "0.00E+00"),
    ("Fraction (1 1/2)", "# ?/?"),
    ("Date (2026-08-26)", "yyyy-mm-dd"),
    ("Date (26/08/2026)", "dd/mm/yyyy"),
    ("Date (Aug 26, 2026)", "mmm d, yyyy"),
    ("Time (14:30)", "hh:mm"),
    ("Time (2:30 PM)", "h:mm AM/PM"),
    ("Date & time", "yyyy-mm-dd hh:mm"),
    ("Text", "@"),
]

_DATE_TOKEN_RE = re.compile(r"(yyyy|yy|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|AM/PM|am/pm)")
_MONTHS = ["January", "February", "March", "April", "May", "June", "July",
           "August", "September", "October", "November", "December"]
_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def is_date_format(code: str) -> bool:
    if not code or code == GENERAL:
        return False
    return _looks_like_date_code(code)


def excel_serial_to_datetime(n: float) -> _dt.datetime:
    return _dt.datetime(1899, 12, 30) + _dt.timedelta(days=float(n))


def datetime_to_serial(d) -> float:
    if isinstance(d, _dt.datetime):
        base = _dt.datetime(1899, 12, 30)
    else:
        d = _dt.datetime(d.year, d.month, d.day)
        base = _dt.datetime(1899, 12, 30)
    delta = d - base
    return delta.days + delta.seconds / 86400.0


def _format_date(value, code: str) -> str:
    if isinstance(value, (int, float)) and not isinstance(value, bool):
        dt = excel_serial_to_datetime(value)
    elif isinstance(value, _dt.datetime):
        dt = value
    elif isinstance(value, _dt.date):
        dt = _dt.datetime(value.year, value.month, value.day)
    else:
        return str(value)

    ampm = bool(re.search(r"am/pm", code, re.IGNORECASE))
    out = []
    pos = 0
    prev_token = ""
    for m in _DATE_TOKEN_RE.finditer(code):
        out.append(code[pos:m.start()].replace('"', ""))
        tok = m.group()
        low = tok.lower()
        if low == "yyyy":
            out.append(f"{dt.year:04d}")
        elif low == "yy":
            out.append(f"{dt.year % 100:02d}")
        elif low == "mmmm":
            out.append(_MONTHS[dt.month - 1])
        elif low == "mmm":
            out.append(_MONTHS[dt.month - 1][:3])
        elif low in ("mm", "m"):
            # 'm' straight after an hour token means minutes
            if prev_token.lower() in ("h", "hh"):
                out.append(f"{dt.minute:02d}" if low == "mm" else str(dt.minute))
            else:
                out.append(f"{dt.month:02d}" if low == "mm" else str(dt.month))
        elif low == "dddd":
            out.append(_DAYS[dt.weekday()])
        elif low == "ddd":
            out.append(_DAYS[dt.weekday()][:3])
        elif low == "dd":
            out.append(f"{dt.day:02d}")
        elif low == "d":
            out.append(str(dt.day))
        elif low in ("hh", "h"):
            h = dt.hour % 12 or 12 if ampm else dt.hour
            out.append(f"{h:02d}" if low == "hh" else str(h))
        elif low in ("ss", "s"):
            out.append(f"{dt.second:02d}" if low == "ss" else str(dt.second))
        elif low == "am/pm":
            out.append("AM" if dt.hour < 12 else "PM")
        prev_token = tok
        pos = m.end()
    out.append(code[pos:].replace('"', ""))
    return "".join(out)


def _format_fraction(value: float, denom_digits: int = 1) -> str:
    from fractions import Fraction
    whole = int(value)
    frac = abs(value - whole)
    if frac < 1e-9:
        return str(whole)
    limit = 10 ** denom_digits - 1
    f = Fraction(frac).limit_denominator(limit)
    if f.numerator == 0:
        return str(whole)
    sign = "-" if value < 0 and whole == 0 else ""
    if whole:
        return f"{whole} {f.numerator}/{f.denominator}"
    return f"{sign}{f.numerator}/{f.denominator}"


def _format_number_section(value: float, code: str) -> str:
    literals = {}

    def stash(text: str) -> str:
        # the key must contain no format characters, so it is never mistaken
        # for a digit placeholder further down
        key = "\x00" + "\x01" * (len(literals) + 1) + "\x00"
        literals[key] = text
        return key

    code = re.sub(r'"([^"]*)"', lambda m: stash(m.group(1)), code)
    code = re.sub(r"\\(.)", lambda m: stash(m.group(1)), code)

    if "%" in code:
        value *= 100

    if re.search(r"[eE]\+?0", code):
        dec = 0
        m = re.search(r"\.(0+)[eE]", code)
        if m:
            dec = len(m.group(1))
        mant, exp = f"{value:.{dec}E}".split("E")
        return _restore(f"{mant}E{exp[0]}{int(exp[1:]):02d}", literals)

    if "/" in code and "?" in code:
        digits = code.count("?", code.index("/"))
        return _restore(_format_fraction(value, max(1, digits)), literals)

    # the numeric placeholder is the first run containing a # or a 0
    m = re.search(r"[#0][#0,]*(?:\.[#0]*)?", code)
    if not m:
        return _restore(code, literals)
    placeholder = m.group()
    if "." in placeholder:
        int_part, dec_part = placeholder.split(".", 1)
    else:
        int_part, dec_part = placeholder, ""
    decimals = len(dec_part)
    use_comma = "," in int_part

    n = round(abs(value), decimals)
    s = f"{n:.{decimals}f}"
    ip, _, dp = s.partition(".")

    min_int_digits = int_part.replace(",", "").count("0")
    if len(ip) < min_int_digits:
        ip = ip.rjust(min_int_digits, "0")
    if min_int_digits == 0 and ip == "0" and decimals:
        ip = ""
    if use_comma and ip:
        ip = f"{int(ip):,}"

    if dp and "#" in dec_part:          # trailing optional decimals are dropped
        keep = dec_part.count("0")
        dp = dp.rstrip("0")
        while len(dp) < keep:
            dp += "0"

    num = ip + ("." + dp if dp else "")
    body = code[:m.start()] + num + code[m.end():]
    return _restore(body, literals)


def _restore(text: str, literals: dict) -> str:
    for key, lit in literals.items():
        text = text.replace(key, lit)
    return text.replace("%", "%")


def format_value(value, code: str) -> str:
    """Render *value* using a number-format *code*."""
    from .formula import ExcelError, to_text

    if isinstance(value, ExcelError):
        return value.text
    if value is None or value == "":
        return ""
    if not code or code == GENERAL:
        return _general(value)
    if code == "@":
        return to_text(value)

    sections = _split_sections(code)
    if isinstance(value, (_dt.datetime, _dt.date)) or _looks_like_date_code(sections[0]):
        if isinstance(value, (int, float, _dt.datetime, _dt.date)) and not isinstance(value, bool):
            return _format_date(value, sections[0])

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, str):
        try:
            value = float(value)
        except ValueError:
            return value

    if value > 0 or (value == 0 and len(sections) < 3):
        section = sections[0]
    elif value < 0:
        section = sections[1] if len(sections) > 1 else sections[0]
    else:
        section = sections[2] if len(sections) > 2 else sections[0]

    neg_prefix = ""
    if value < 0:
        if len(sections) > 1:
            value = abs(value)  # explicit negative section supplies its own sign
        else:
            neg_prefix = "-"
            value = abs(value)
    return neg_prefix + _format_number_section(value, section)


def _split_sections(code: str):
    out, buf, in_q = [], "", False
    for ch in code:
        if ch == '"':
            in_q = not in_q
            buf += ch
        elif ch == ";" and not in_q:
            out.append(buf)
            buf = ""
        else:
            buf += ch
    out.append(buf)
    return out


def _looks_like_date_code(code: str) -> bool:
    stripped = re.sub(r'"[^"]*"', "", code)
    return bool(re.search(r"(yy|yyyy|mmm|dd|hh|ss|am/pm)", stripped, re.IGNORECASE)) or (
        bool(re.search(r"\bm\b|\bd\b|\bh\b", stripped)) and not re.search(r"[#0]", stripped)
    )


def _general(value) -> str:
    from .formula import to_text
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, _dt.datetime):
        if value.hour or value.minute or value.second:
            return value.strftime("%Y-%m-%d %H:%M")
        return value.strftime("%Y-%m-%d")
    if isinstance(value, _dt.date):
        return value.strftime("%Y-%m-%d")
    if isinstance(value, float):
        if value != value or value in (float("inf"), float("-inf")):
            return "#NUM!"
        if value == int(value) and abs(value) < 1e15:
            return str(int(value))
        r = repr(round(value, 10))
        return r
    return to_text(value)


def right_aligned(value) -> bool:
    """Numbers and dates align right by default, as spreadsheets do."""
    return isinstance(value, (int, float, _dt.date, _dt.datetime)) and not isinstance(value, bool)
