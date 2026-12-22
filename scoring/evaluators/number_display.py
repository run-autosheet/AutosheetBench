"""Render a cell value through an Excel number format, as a user reads it.

Format checks compare this text instead of format codes, so equivalent codes
pass (``0.0%;-0.0%`` and ``0.0%``, ``dd/mm/yy;@`` and ``dd/mm/yy``, a locale
tag, an accounting layout) and any code that shows something else fails.
Supported: sections with conditions, literals, escapes, padding (``_x`` is a
space, ``*x`` is dropped), colours and locale tags, ``0 # ?`` digits with
decimals, grouping and trailing-comma scaling (after the integer digits or
the decimals), ``%``, scientific notation,
date and time tokens and ``@``. ``display`` returns None for codes it cannot
read, so callers fall back to comparing codes.
"""
import re
from datetime import date, datetime, time, timedelta

from openpyxl.utils.datetime import from_excel, to_excel

_CONDITION = re.compile(r"\[(<=|>=|<>|<|>|=)(-?\d+(?:\.\d+)?)\]")
_TOKEN = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]|AM/PM|A/P|[yY]+|[mM]+|[dD]+|[hH]+|[sS]+|E[+-]|e[+-]|.', re.S)
_MONTHS = ["January", "February", "March", "April", "May", "June", "July", "August",
           "September", "October", "November", "December"]
_DAYS = ["Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday", "Sunday"]


def _sections(code):
    sections, current, quoted, escaped = [], "", False, False
    for ch in code:
        if escaped:
            current += ch
            escaped = False
            continue
        if ch == "\\":
            escaped = True
        elif ch == '"':
            quoted = not quoted
        elif ch == ";" and not quoted:
            sections.append(current)
            current = ""
            continue
        current += ch
    return sections + [current]


def _compare(op, value, limit):
    return {"<": value < limit, ">": value > limit, "<=": value <= limit, ">=": value >= limit,
            "=": value == limit, "<>": value != limit}[op]


def _pick(sections, value):
    """The section that displays ``value`` and whether it shows the minus sign itself."""
    if isinstance(value, str):
        text = next((s for s in sections[3:4]), None)
        if text is None:
            text = sections[0] if "@" in sections[0] else "@"
        return text, False
    numeric = sections[:3]
    conditions = [_CONDITION.search(s) for s in numeric]
    if any(conditions):
        for section, condition in zip(numeric, conditions):
            if condition and _compare(condition[1], value, float(condition[2])):
                return section, True
        rest = [s for s, c in zip(numeric, conditions) if not c]
        return (rest[0] if rest else numeric[-1]), True
    if value < 0 and len(numeric) > 1:
        return numeric[1], True  # The negative section writes its own sign, or none.
    if value == 0 and len(numeric) > 2:
        return numeric[2], False
    return numeric[0], False


def _number_text(value, pattern):
    """Digits of ``value`` laid out by a numeric pattern such as #,##0.00."""
    # Commas after the last digit placeholder divide by 1,000 each, whether
    # they follow the integer digits (0,"K") or the decimals (0.0,,"M").
    core = pattern.rstrip(",")
    scale = len(pattern) - len(core)
    integer_part, _, decimal_part = core.partition(".")
    grouping = "," in integer_part.strip(",")
    if decimal_part:
        scale += len(integer_part) - len(integer_part.rstrip(","))
    value /= 1000 ** scale
    decimals = sum(ch in "0#?" for ch in decimal_part)
    rounded = f"{abs(value):.{decimals}f}"
    whole, _, fraction = rounded.partition(".")
    min_whole = integer_part.count("0")
    whole = whole.lstrip("0") or ""
    whole = whole.rjust(min_whole, "0")
    if grouping and whole:
        whole = f"{int(whole):,}"
    if decimal_part:
        keep = sum(ch == "0" for ch in decimal_part)
        trimmed = fraction.rstrip("0")
        fraction = trimmed.ljust(keep, "0") if len(trimmed) < keep else trimmed
        return whole + ("." + fraction if fraction or "." in pattern else "")
    return whole


def _date_text(value, tokens):
    moment = from_excel(value) if not isinstance(value, (datetime, date)) else value
    if isinstance(moment, time):
        # A serial below 1 is a time of day on Excel's day zero, which has no
        # calendar date; it never displays like a real date.
        moment = datetime.combine(date(1899, 12, 31), moment)
    if isinstance(moment, date) and not isinstance(moment, datetime):
        moment = datetime.combine(moment, time())
    twelve = any(t.upper() in ("AM/PM", "A/P") for t in tokens)
    out, last = [], None
    for i, token in enumerate(tokens):
        low = token.lower()
        if low[:1] == "y":
            out.append(str(moment.year)[-2:] if len(low) <= 2 else str(moment.year))
        elif low[:1] == "m":
            later = next((t.lower() for t in tokens[i + 1:] if t.strip() and t.lower()[:1] in "ydhs"), "")
            minute = last in ("h",) or later[:1] == "s"
            if minute and len(low) <= 2:
                out.append(f"{moment.minute:0{len(low)}d}")
            else:
                out.append({1: str(moment.month), 2: f"{moment.month:02d}", 3: _MONTHS[moment.month - 1][:3],
                            5: _MONTHS[moment.month - 1][0]}.get(len(low), _MONTHS[moment.month - 1]))
        elif low[:1] == "d":
            out.append({1: str(moment.day), 2: f"{moment.day:02d}", 3: _DAYS[moment.weekday()][:3]}.get(
                len(low), _DAYS[moment.weekday()]))
        elif low[:1] == "h":
            hour = moment.hour % 12 or 12 if twelve else moment.hour
            out.append(f"{hour:0{min(len(low), 2)}d}")
        elif low[:1] == "s":
            out.append(f"{moment.second:0{min(len(low), 2)}d}")
        elif token.upper() in ("AM/PM", "A/P"):
            out.append(("AM" if moment.hour < 12 else "PM")[:1 if token.upper() == "A/P" else 2])
        else:
            out.append(token)
        if low[:1] in "hmsdy":
            last = low[:1]
    return "".join(out)


def display(value, code, epoch=None):
    """The text ``value`` shows with number format ``code``; None if unreadable."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"
    if isinstance(value, (datetime, date, time, timedelta)):
        value = to_excel(value, epoch) if epoch else to_excel(value)
    code = code or "General"
    if code.strip().lower() == "general":
        if isinstance(value, str):
            return value
        return f"{value:.10g}" if not float(value).is_integer() else str(int(value))
    try:
        section, signed = _pick(_sections(code), value)
        literal, digits, kinds = [], [], set()
        for token in _TOKEN.findall(section):
            if token.startswith('"'):
                literal.append(("lit", token[1:-1]))
            elif token.startswith("\\"):
                literal.append(("lit", token[1:]))
            elif token.startswith("_"):
                literal.append(("lit", " "))
            elif token.startswith("*"):
                continue
            elif token.startswith("["):
                currency = re.fullmatch(r"\[\$([^\]-]*)(?:-[^\]]*)?\]", token)
                if currency:
                    literal.append(("lit", currency.group(1)))
                elif re.fullmatch(r"\[[hms]+\]", token, re.I):
                    return None  # Elapsed time: not used by these checks.
                continue
            elif token == "@":
                literal.append(("text", ""))
            elif token.lower()[:1] in "ymdhs" or token.upper() in ("AM/PM", "A/P"):
                kinds.add("date")
                literal.append(("date", token))
            elif token in "0#?.," or token in ("E+", "E-", "e+", "e-"):
                kinds.add("number")
                literal.append(("digit", token))
            elif token == "%":
                kinds.add("percent")
                literal.append(("lit", "%"))
            else:
                literal.append(("lit", token))
        if isinstance(value, str):
            return "".join(value if kind == "text" else text for kind, text in literal if kind in ("lit", "text"))
        if "date" in kinds:
            date_tokens = [text for kind, text in literal if kind in ("date", "lit")]
            return _date_text(value, date_tokens)
        number = value * (100 if "percent" in kinds else 1)
        pattern = "".join(text for kind, text in literal if kind == "digit")
        if re.search(r"[Ee][+-]", pattern):
            mantissa = re.split(r"[Ee][+-]", pattern, maxsplit=1)[0]
            decimals = sum(ch in "0#?" for ch in mantissa.partition(".")[2])
            body = f"{abs(number):.{decimals}E}"
        else:
            body = _number_text(number, pattern) if pattern else ""
        out, placed = [], False
        for kind, text in literal:
            if kind == "digit":
                if not placed:
                    out.append(body)
                    placed = True
            elif kind == "lit":
                out.append(text)
        text = "".join(out)
        if number < 0 and not signed and body.strip("0.,") != "":
            text = "-" + text
        return text
    except (ValueError, TypeError, OverflowError, IndexError, AttributeError):
        return None


_COLOUR = re.compile(r"\[(Black|White|Red|Green|Blue|Yellow|Magenta|Cyan|Color\s*\d+)\]", re.I)


def colour(value, code):
    """The colour a number format gives ``value`` ([Red], [Color10]), lower case, or None."""
    if code is None or isinstance(value, (str, bool)) or value is None:
        return None
    try:
        section, _ = _pick(_sections(code), value)
    except (ValueError, TypeError, IndexError):
        return None
    found = _COLOUR.search(section)
    return re.sub(r"\s+", "", found.group(1)).lower() if found else None
