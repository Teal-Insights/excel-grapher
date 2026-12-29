r"""Excel custom number format parser and formatter (ECMA-376 / `TEXT`).

Implements Excel's custom format-code grammar for `TEXT(value, format_text)`:

- Up to 4 `;`-separated sections (`positive;negative;zero;text`) plus
  conditional sections (`[>=1000]...`), color tags (`[Red]`), currency/locale
  tags (`[$€-407]`), escapes (`\x`), quoted literals (`"..."`), width spaces
  (`_x`), and repeat-fill tokens (`*x`).
- Numeric placeholders (`0`, `#`, `?`), explicit decimal points, thousands
  grouping and trailing scaling commas, percentages (`%`), embedded literals,
  scientific and engineering notation (`E+`, `E-`), and fractions (`# ?/?`,
  `# ?/8`).
- Date and time formats (1900 date system including serial `0` = `1900-01-00`
  and Excel's `1900-02-29` leap-year bug at serial `60`), `m`/`mm` month vs.
  minute disambiguation, 12/24-hour clocks (`AM/PM`, `A/P`), fractional
  seconds (`.0`..`.000`), and elapsed durations (`[h]`, `[m]`, `[s]`).
- `General` and `@` text-section formatting.
"""

from __future__ import annotations

import math
from dataclasses import dataclass
from datetime import date, timedelta
from decimal import Decimal, localcontext
from fractions import Fraction
from functools import lru_cache

from .coercions import format_general_number
from .types import XlError

__all__ = ["format_excel_text"]

_NF_COLOR_NAMES: frozenset[str] = frozenset(
    {"black", "blue", "cyan", "green", "magenta", "red", "white", "yellow"}
)
_NF_UNQUOTED_LITERALS: frozenset[str] = frozenset("$+-():!^&'~{}=<> ")
_NF_MONTH_NAMES: tuple[str, ...] = (
    "",
    "January",
    "February",
    "March",
    "April",
    "May",
    "June",
    "July",
    "August",
    "September",
    "October",
    "November",
    "December",
)
_NF_MONTH_ABBRS: tuple[str, ...] = (
    "",
    "Jan",
    "Feb",
    "Mar",
    "Apr",
    "May",
    "Jun",
    "Jul",
    "Aug",
    "Sep",
    "Oct",
    "Nov",
    "Dec",
)
# Excel serial_days % 7 -> 0=Saturday, 1=Sunday, ..., 6=Friday across all serials >= 0.
_NF_WEEKDAY_NAMES: tuple[str, ...] = (
    "Saturday",
    "Sunday",
    "Monday",
    "Tuesday",
    "Wednesday",
    "Thursday",
    "Friday",
)
_NF_WEEKDAY_ABBRS: tuple[str, ...] = ("Sat", "Sun", "Mon", "Tue", "Wed", "Thu", "Fri")
_NF_EPOCH_POST_BUG = date(1899, 12, 30)
_NF_EPOCH_PRE_BUG = date(1899, 12, 31)
_NF_MAX_DATE_SERIAL = 2958466.0  # 9999-12-31 is 2958465


@dataclass(frozen=True)
class _NfCondition:
    """Section condition such as `[>=1000]` or `[<0]`."""

    op: str
    threshold: float


@dataclass(frozen=True)
class _NfToken:
    """Single lexed token inside a format section."""

    kind: str
    text: str


@dataclass(frozen=True)
class _NfNumericSpec:
    """Compiled fixed/mantissa/exponent numeric layout."""

    int_tokens: tuple[_NfToken, ...]
    frac_tokens: tuple[_NfToken, ...]
    has_dot: bool
    use_grouping: bool
    scale_commas: int
    percent_count: int
    int_placeholder_count: int
    frac_placeholder_count: int
    has_int_hash_or_q: bool


@dataclass(frozen=True)
class _NfFractionSpec:
    """Compiled fraction layout such as `# ?/?` or `0 ?/4`."""

    int_tokens: tuple[_NfToken, ...]
    sep_tokens: tuple[_NfToken, ...]
    num_tokens: tuple[_NfToken, ...]
    denom_tokens: tuple[_NfToken, ...]
    trailing_tokens: tuple[_NfToken, ...]
    has_int_part: bool
    fixed_denom: int | None
    max_denom: int
    use_grouping: bool
    percent_count: int
    scale_commas: int


@dataclass(frozen=True)
class _NfDateSpec:
    """Compiled date/time section layout."""

    tokens: tuple[_NfToken, ...]
    has_ampm: bool
    fsec_digits: int


_NF_SYSDATE_TOKENS: tuple[_NfToken, ...] = (
    _NfToken("date", "dddd"),
    _NfToken("lit", ","),
    _NfToken("lit", " "),
    _NfToken("date", "mmmm"),
    _NfToken("lit", " "),
    _NfToken("date", "d"),
    _NfToken("lit", ","),
    _NfToken("lit", " "),
    _NfToken("date", "yyyy"),
)
_NF_SYSTIME_TOKENS: tuple[_NfToken, ...] = (
    _NfToken("date", "h"),
    _NfToken("lit", ":"),
    _NfToken("date", "mm"),
    _NfToken("lit", ":"),
    _NfToken("date", "ss"),
    _NfToken("lit", " "),
    _NfToken("date", "ampm:AM/PM"),
)


@dataclass(frozen=True)
class _NfSection:
    """One compiled section of an Excel custom format string."""

    kind: str  # "empty", "general", "text", "literal", "fixed", "sci", "fraction", "date"
    condition: _NfCondition | None
    tokens: tuple[_NfToken, ...] = ()
    numeric: _NfNumericSpec | None = None
    exp_numeric: _NfNumericSpec | None = None
    exp_always_plus: bool = False
    fraction: _NfFractionSpec | None = None
    date_spec: _NfDateSpec | None = None


def _nf_condition_matches(cond: _NfCondition, value: float) -> bool:
    """Return True if *value* satisfies *cond*."""
    op = cond.op
    t = cond.threshold
    if op == "<":
        return value < t
    if op == "<=":
        return value <= t
    if op == ">":
        return value > t
    if op == ">=":
        return value >= t
    if op == "=":
        return value == t
    if op == "<>":
        return value != t
    return False


def _nf_condition_is_strictly_negative(cond: _NfCondition) -> bool:
    """Return True when a condition can only match negative values."""
    if cond.op == "<" and cond.threshold <= 0:
        return True
    if cond.op == "<=" and cond.threshold < 0:
        return True
    return cond.op == "=" and cond.threshold < 0


def _nf_split_sections(fmt: str) -> list[str] | None:
    """Split *fmt* on unescaped, unquoted, unbracketed `;` into 1..4 sections."""
    sections: list[str] = []
    buf: list[str] = []
    in_quote = False
    in_bracket = False
    i = 0
    n = len(fmt)
    while i < n:
        ch = fmt[i]
        if in_quote:
            buf.append(ch)
            if ch == '"':
                in_quote = False
            i += 1
            continue
        if in_bracket:
            buf.append(ch)
            if ch == "]":
                in_bracket = False
            i += 1
            continue
        if ch == '"':
            in_quote = True
            buf.append(ch)
            i += 1
        elif ch == "[":
            in_bracket = True
            buf.append(ch)
            i += 1
        elif ch in ("\\", "_", "*"):
            if i + 1 >= n:
                return None
            buf.append(ch)
            buf.append(fmt[i + 1])
            i += 2
        elif ch == ";":
            sections.append("".join(buf))
            buf.clear()
            i += 1
        else:
            buf.append(ch)
            i += 1
    if in_quote or in_bracket:
        return None
    sections.append("".join(buf))
    if len(sections) > 4:
        return None
    return sections


def _nf_parse_bracket(inner: str) -> tuple[str, object] | None:
    """Classify the contents of a `[...]` bracket token.

    Returns `("elapsed", code)`, `("sysdate", "F800")`, `("systime", "F400")`,
    `("lit", text)`, `("cond", _NfCondition)`, `("ignore", None)`, or `None`
    for invalid bracket syntax.
    """
    if not inner:
        return None
    lower = inner.lower()
    if lower[0] in ("h", "m", "s") and all(c == lower[0] for c in lower):
        return ("elapsed", f"e{lower[0]}:{len(lower)}")
    if inner[0] == "$":
        sym, sep, locale = inner[1:].partition("-")
        if not sym and sep:
            code = locale.upper().lstrip("0")
            if code == "F800":
                return ("sysdate", "F800")
            if code == "F400":
                return ("systime", "F400")
        return ("lit", sym) if sym else ("ignore", None)
    for op in ("<=", ">=", "<>", "<", ">", "="):
        if inner.startswith(op):
            rhs = inner[len(op) :].strip()
            if not rhs:
                return None
            try:
                val = float(rhs)
            except ValueError:
                return None
            if not math.isfinite(val):
                return None
            return ("cond", _NfCondition(op, val))
    if lower in _NF_COLOR_NAMES:
        return ("ignore", None)
    if lower.startswith("color"):
        rest = lower[5:].strip()
        if rest.isdigit() and 1 <= int(rest) <= 56:
            return ("ignore", None)
    return None


def _nf_lex_section(sec: str) -> tuple[list[_NfToken], _NfCondition | None] | None:
    """Lex a single format section into tokens and an optional condition."""
    tokens: list[_NfToken] = []
    condition: _NfCondition | None = None
    i = 0
    n = len(sec)
    while i < n:
        ch = sec[i]
        if ch == '"':
            end = sec.find('"', i + 1)
            if end == -1:
                return None
            if end > i + 1:
                tokens.append(_NfToken("lit", sec[i + 1 : end]))
            i = end + 1
        elif ch == "\\":
            if i + 1 >= n:
                return None
            tokens.append(_NfToken("lit", sec[i + 1]))
            i += 2
        elif ch == "_":
            if i + 1 >= n:
                return None
            tokens.append(_NfToken("lit", " "))
            i += 2
        elif ch == "*":
            if i + 1 >= n:
                return None
            i += 2
        elif ch == "[":
            end = sec.find("]", i + 1)
            if end == -1:
                return None
            parsed = _nf_parse_bracket(sec[i + 1 : end])
            if parsed is None:
                return None
            kind, payload = parsed
            if kind == "elapsed":
                assert isinstance(payload, str)
                tokens.append(_NfToken("date", payload))
            elif kind in ("sysdate", "systime"):
                assert isinstance(payload, str)
                tokens.append(_NfToken(kind, payload))
            elif kind == "lit":
                assert isinstance(payload, str)
                tokens.append(_NfToken("lit", payload))
            elif kind == "cond":
                if condition is not None:
                    return None
                assert isinstance(payload, _NfCondition)
                condition = payload
            i = end + 1
        elif sec[i : i + 7].lower() == "general":
            tokens.append(_NfToken("general", "General"))
            i += 7
        elif sec[i : i + 5].lower() == "am/pm":
            tokens.append(_NfToken("date", f"ampm:{sec[i : i + 2]}/{sec[i + 3 : i + 5]}"))
            i += 5
        elif sec[i : i + 3].lower() == "a/p":
            tokens.append(_NfToken("date", f"ampm:{sec[i]}/{sec[i + 2]}"))
            i += 3
        elif ch == "E" and i + 1 < n and sec[i + 1] in ("+", "-"):
            tokens.append(_NfToken("exp", "E" + sec[i + 1]))
            i += 2
        elif ch.lower() in ("y", "m", "d", "h", "s"):
            letter = ch.lower()
            j = i + 1
            while j < n and sec[j].lower() == letter:
                j += 1
            run = j - i
            if letter == "y":
                code = "yy" if run <= 2 else "yyyy"
            elif letter == "m":
                if run == 1:
                    code = "m"
                elif run == 2:
                    code = "mm"
                elif run == 3:
                    code = "mmm"
                elif run == 5:
                    code = "mmmmm"
                else:
                    code = "mmmm"
            elif letter == "d":
                code = "d" * min(run, 4)
            elif letter == "h":
                code = "h" if run == 1 else "hh"
            else:
                code = "s" if run == 1 else "ss"
            tokens.append(_NfToken("date", code))
            i = j
        elif ch in ("0", "#", "?"):
            tokens.append(_NfToken("digit", ch))
            i += 1
        elif "1" <= ch <= "9":
            tokens.append(_NfToken("lit_digit", ch))
            i += 1
        elif ch == ".":
            tokens.append(_NfToken("dot", "."))
            i += 1
        elif ch == ",":
            tokens.append(_NfToken("comma", ","))
            i += 1
        elif ch == "%":
            tokens.append(_NfToken("percent", "%"))
            i += 1
        elif ch == "/":
            tokens.append(_NfToken("slash", "/"))
            i += 1
        elif ch == "@":
            tokens.append(_NfToken("at", "@"))
            i += 1
        elif ch in _NF_UNQUOTED_LITERALS or ord(ch) > 127:
            tokens.append(_NfToken("lit", ch))
            i += 1
        else:
            return None
    return tokens, condition


def _nf_compile_date_section(
    tokens: list[_NfToken], condition: _NfCondition | None
) -> _NfSection | None:
    """Compile a section containing date/time tokens."""
    if any(t.kind in ("general", "exp", "at") for t in tokens):
        return None
    resolved: list[_NfToken] = []
    i = 0
    n = len(tokens)
    while i < n:
        tok = tokens[i]
        if (
            tok.kind == "dot"
            and resolved
            and resolved[-1].kind == "date"
            and (resolved[-1].text in ("s", "ss") or resolved[-1].text.startswith("es:"))
        ):
            j = i + 1
            while j < n and tokens[j].kind == "digit" and tokens[j].text == "0":
                j += 1
            zeros = j - (i + 1)
            if zeros > 3:
                return None
            if zeros > 0:
                resolved.append(_NfToken("date", f"fsec:{zeros}"))
                i = j
                continue
            resolved.append(_NfToken("lit", "."))
            i += 1
        elif tok.kind in ("digit", "lit_digit"):
            return None
        elif tok.kind in ("comma", "slash", "dot", "percent"):
            resolved.append(_NfToken("lit", tok.text))
            i += 1
        else:
            resolved.append(tok)
            i += 1

    # Disambiguate `m` / `mm` (minute if immediately after `h` or before `s`, else month).
    date_indices = [idx for idx, t in enumerate(resolved) if t.kind == "date"]
    for pos, idx in enumerate(date_indices):
        code = resolved[idx].text
        if code not in ("m", "mm"):
            continue
        prev_code = resolved[date_indices[pos - 1]].text if pos > 0 else ""
        next_code = resolved[date_indices[pos + 1]].text if pos + 1 < len(date_indices) else ""
        is_minute = (
            prev_code in ("h", "hh")
            or prev_code.startswith("eh:")
            or next_code in ("s", "ss")
            or next_code.startswith("es:")
        )
        if is_minute:
            resolved[idx] = _NfToken("date", "min" if code == "m" else "mmin")
        else:
            resolved[idx] = _NfToken("date", "mon" if code == "m" else "mmon")

    has_ampm = any(t.kind == "date" and t.text.startswith("ampm:") for t in resolved)
    fsec_digits = max(
        (
            int(t.text.split(":")[1])
            for t in resolved
            if t.kind == "date" and t.text.startswith("fsec:")
        ),
        default=0,
    )
    return _NfSection(
        kind="date",
        condition=condition,
        date_spec=_NfDateSpec(
            tokens=tuple(resolved),
            has_ampm=has_ampm,
            fsec_digits=fsec_digits,
        ),
    )


def _nf_compile_numeric_spec(
    tokens: list[_NfToken], *, allow_dot: bool = True
) -> _NfNumericSpec | None:
    """Compile a numeric token list (fixed, mantissa, or exponent) into `_NfNumericSpec`."""
    percent_count = 0
    normalized: list[_NfToken] = []
    dot_indices: list[int] = []
    for tok in tokens:
        if tok.kind == "percent":
            percent_count += 1
            normalized.append(_NfToken("lit", "%"))
        elif tok.kind == "slash":
            normalized.append(_NfToken("lit", "/"))
        elif tok.kind == "lit_digit":
            normalized.append(_NfToken("lit", tok.text))
        elif tok.kind == "dot":
            dot_indices.append(len(normalized))
            normalized.append(tok)
        else:
            normalized.append(tok)

    if len(dot_indices) > 1 or (dot_indices and not allow_dot):
        return None

    has_dot = bool(dot_indices)
    if has_dot:
        dot_idx = dot_indices[0]
        int_raw = normalized[:dot_idx]
        frac_raw = normalized[dot_idx + 1 :]
    else:
        int_raw = normalized
        frac_raw = []

    use_grouping = False
    scale_commas = 0

    int_digit_indices = [i for i, t in enumerate(int_raw) if t.kind == "digit"]
    int_tokens: list[_NfToken] = []
    if int_digit_indices:
        first_d = int_digit_indices[0]
        last_d = int_digit_indices[-1]
        trailing_end = last_d + 1
        while trailing_end < len(int_raw) and int_raw[trailing_end].kind == "comma":
            trailing_end += 1
        scale_commas += trailing_end - (last_d + 1)
        for idx, tok in enumerate(int_raw):
            if tok.kind == "comma":
                if first_d < idx < last_d:
                    use_grouping = True
                elif last_d < idx < trailing_end:
                    continue
                else:
                    int_tokens.append(_NfToken("lit", ","))
            else:
                int_tokens.append(tok)
    else:
        for tok in int_raw:
            int_tokens.append(_NfToken("lit", ",") if tok.kind == "comma" else tok)

    frac_digit_indices = [i for i, t in enumerate(frac_raw) if t.kind == "digit"]
    frac_tokens: list[_NfToken] = []
    if frac_digit_indices:
        last_fd = frac_digit_indices[-1]
        f_trailing_end = last_fd + 1
        while f_trailing_end < len(frac_raw) and frac_raw[f_trailing_end].kind == "comma":
            f_trailing_end += 1
        scale_commas += f_trailing_end - (last_fd + 1)
        for idx, tok in enumerate(frac_raw):
            if tok.kind == "comma":
                if last_fd < idx < f_trailing_end:
                    continue
                frac_tokens.append(_NfToken("lit", ","))
            else:
                frac_tokens.append(tok)
    else:
        for tok in frac_raw:
            frac_tokens.append(_NfToken("lit", ",") if tok.kind == "comma" else tok)

    has_int_hash_or_q = any(t.kind == "digit" and t.text in ("#", "?") for t in int_tokens)
    return _NfNumericSpec(
        int_tokens=tuple(int_tokens),
        frac_tokens=tuple(frac_tokens),
        has_dot=has_dot,
        use_grouping=use_grouping,
        scale_commas=scale_commas,
        percent_count=percent_count,
        int_placeholder_count=len(int_digit_indices),
        frac_placeholder_count=len(frac_digit_indices),
        has_int_hash_or_q=has_int_hash_or_q,
    )


def _nf_try_compile_fraction(
    tokens: list[_NfToken], condition: _NfCondition | None
) -> _NfSection | None:
    """Compile a fraction format section if *tokens* represent one, else `None`."""
    slash_indices = [i for i, t in enumerate(tokens) if t.kind == "slash"]
    if len(slash_indices) != 1:
        return None
    if any(t.kind == "dot" for t in tokens):
        return None
    slash_idx = slash_indices[0]
    before = tokens[:slash_idx]
    after = tokens[slash_idx + 1 :]

    # Numerator: contiguous digit placeholders immediately before `/`.
    num_end = len(before)
    num_start = num_end
    while num_start > 0 and before[num_start - 1].kind == "digit":
        num_start -= 1
    if num_start == num_end:
        return None
    num_tokens = before[num_start:num_end]

    # Denominator: contiguous digit placeholders and/or unquoted ASCII digits after `/`.
    denom_end = 0
    while denom_end < len(after) and after[denom_end].kind in ("digit", "lit_digit"):
        denom_end += 1
    if denom_end == 0:
        return None
    denom_raw = after[:denom_end]
    trailing_raw = after[denom_end:]

    has_fixed_digit = any(t.kind == "lit_digit" for t in denom_raw)
    if has_fixed_digit:
        denom_str = "".join(t.text for t in denom_raw)
        if not denom_str.isdigit() or int(denom_str) <= 0:
            return None
        fixed_denom: int | None = int(denom_str)
        max_denom = fixed_denom
    else:
        fixed_denom = None
        max_denom = 10 ** len(denom_raw) - 1

    # Split prefix before numerator into optional integer part + separator literals.
    prefix = before[:num_start]
    int_digit_indices = [i for i, t in enumerate(prefix) if t.kind == "digit"]
    has_int_part = bool(int_digit_indices)
    use_grouping = False
    percent_count = 0
    scale_commas = 0

    if has_int_part:
        last_int_d = int_digit_indices[-1]
        first_int_d = int_digit_indices[0]
        trailing_c = last_int_d + 1
        while trailing_c < len(prefix) and prefix[trailing_c].kind == "comma":
            trailing_c += 1
        scale_commas += trailing_c - (last_int_d + 1)
        int_tokens: list[_NfToken] = []
        for idx, tok in enumerate(prefix[:trailing_c]):
            if tok.kind == "comma":
                if first_int_d < idx < last_int_d:
                    use_grouping = True
                elif last_int_d < idx < trailing_c:
                    continue
                else:
                    int_tokens.append(_NfToken("lit", ","))
            elif tok.kind == "percent":
                percent_count += 1
                int_tokens.append(_NfToken("lit", "%"))
            elif tok.kind == "lit_digit":
                int_tokens.append(_NfToken("lit", tok.text))
            else:
                int_tokens.append(tok)
        sep_tokens: list[_NfToken] = []
        for tok in prefix[trailing_c:]:
            if tok.kind == "percent":
                percent_count += 1
                sep_tokens.append(_NfToken("lit", "%"))
            elif tok.kind in ("comma", "lit_digit"):
                sep_tokens.append(_NfToken("lit", tok.text))
            else:
                sep_tokens.append(tok)
    else:
        int_tokens = []
        sep_tokens = []
        for tok in prefix:
            if tok.kind == "percent":
                percent_count += 1
                sep_tokens.append(_NfToken("lit", "%"))
            elif tok.kind in ("comma", "lit_digit"):
                sep_tokens.append(_NfToken("lit", tok.text))
            else:
                sep_tokens.append(tok)

    trailing_tokens: list[_NfToken] = []
    for tok in trailing_raw:
        if tok.kind == "percent":
            percent_count += 1
            trailing_tokens.append(_NfToken("lit", "%"))
        elif tok.kind in ("comma", "lit_digit"):
            trailing_tokens.append(_NfToken("lit", tok.text))
        else:
            trailing_tokens.append(tok)

    return _NfSection(
        kind="fraction",
        condition=condition,
        fraction=_NfFractionSpec(
            int_tokens=tuple(int_tokens),
            sep_tokens=tuple(sep_tokens),
            num_tokens=tuple(num_tokens),
            denom_tokens=tuple(denom_raw),
            trailing_tokens=tuple(trailing_tokens),
            has_int_part=has_int_part,
            fixed_denom=fixed_denom,
            max_denom=max_denom,
            use_grouping=use_grouping,
            percent_count=percent_count,
            scale_commas=scale_commas,
        ),
    )


def _nf_compile_section(sec: str) -> _NfSection | None:
    """Lex and compile one format section."""
    lexed = _nf_lex_section(sec)
    if lexed is None:
        return None
    tokens, condition = lexed
    if not tokens:
        return _NfSection(kind="empty", condition=condition)

    has_sys = any(t.kind in ("sysdate", "systime") for t in tokens)
    if has_sys:
        has_explicit = any(t.kind in ("date", "digit", "general", "at", "exp") for t in tokens)
        expanded: list[_NfToken] = []
        for tok in tokens:
            if tok.kind == "sysdate":
                if not has_explicit:
                    expanded.extend(_NF_SYSDATE_TOKENS)
            elif tok.kind == "systime":
                if not has_explicit:
                    expanded.extend(_NF_SYSTIME_TOKENS)
            else:
                expanded.append(tok)
        tokens = expanded
        if not tokens:
            return _NfSection(kind="empty", condition=condition)

    has_date = any(t.kind == "date" for t in tokens)
    has_digit = any(t.kind == "digit" for t in tokens)
    has_general = any(t.kind == "general" for t in tokens)
    has_at = any(t.kind == "at" for t in tokens)
    has_exp = any(t.kind == "exp" for t in tokens)

    if has_date:
        return _nf_compile_date_section(tokens, condition)

    if has_general:
        if has_digit or has_exp or has_at:
            return None
        gen_tokens = tuple(
            _NfToken("lit", t.text)
            if t.kind in ("comma", "slash", "dot", "percent", "lit_digit")
            else t
            for t in tokens
        )
        return _NfSection(kind="general", condition=condition, tokens=gen_tokens)

    if has_at:
        if has_digit or has_exp:
            return None
        text_tokens = tuple(
            _NfToken("lit", t.text)
            if t.kind in ("comma", "slash", "dot", "percent", "lit_digit")
            else t
            for t in tokens
        )
        return _NfSection(kind="text", condition=condition, tokens=text_tokens)

    if has_digit:
        if has_exp:
            exp_indices = [i for i, t in enumerate(tokens) if t.kind == "exp"]
            if len(exp_indices) != 1:
                return None
            exp_idx = exp_indices[0]
            mantissa = _nf_compile_numeric_spec(tokens[:exp_idx], allow_dot=True)
            exponent = _nf_compile_numeric_spec(tokens[exp_idx + 1 :], allow_dot=False)
            if (
                mantissa is None
                or exponent is None
                or exponent.int_placeholder_count == 0
                or (mantissa.int_placeholder_count == 0 and mantissa.frac_placeholder_count == 0)
            ):
                return None
            return _NfSection(
                kind="sci",
                condition=condition,
                numeric=mantissa,
                exp_numeric=exponent,
                exp_always_plus=tokens[exp_idx].text == "E+",
            )
        frac_sec = _nf_try_compile_fraction(tokens, condition)
        if frac_sec is not None:
            return frac_sec
        num_spec = _nf_compile_numeric_spec(tokens, allow_dot=True)
        if num_spec is None:
            return None
        return _NfSection(kind="fixed", condition=condition, numeric=num_spec)

    if has_exp:
        return None
    lit_tokens = tuple(_NfToken("lit", t.text) for t in tokens)
    return _NfSection(kind="literal", condition=condition, tokens=lit_tokens)


@lru_cache(maxsize=256)
def _nf_parse_format(fmt: str) -> tuple[_NfSection, ...] | None:
    """Parse and cache an Excel custom format string into 1..4 sections."""
    raw_sections = _nf_split_sections(fmt)
    if raw_sections is None:
        return None
    compiled: list[_NfSection] = []
    cond_count = 0
    for raw in raw_sections:
        sec = _nf_compile_section(raw)
        if sec is None:
            return None
        if sec.condition is not None:
            cond_count += 1
        compiled.append(sec)
    if cond_count > 2:
        return None
    return tuple(compiled)


def _nf_render_int_tokens(
    tokens: tuple[_NfToken, ...], int_digits: str, *, use_grouping: bool
) -> str:
    """Fill integer placeholders right-to-left with optional thousands grouping."""
    d_positions = [i for i, t in enumerate(tokens) if t.kind == "digit"]
    sig_int = "" if int_digits == "0" else int_digits
    p_count = len(d_positions)

    if p_count == 0:
        if sig_int and use_grouping:
            sig_int = f"{int(sig_int):,}"
        return "".join(t.text for t in tokens) + sig_int

    first_zero = p_count
    for k, pos in enumerate(d_positions):
        if tokens[pos].text == "0":
            first_zero = k
            break

    min_digits = max(len(sig_int), p_count - first_zero)
    display_int = sig_int.zfill(min_digits) if min_digits > 0 else ""

    length = len(display_int)
    d_chunks: list[str] = []
    for j, ch in enumerate(display_int):
        if use_grouping and j > 0 and (length - j) % 3 == 0:
            d_chunks.append("," + ch)
        else:
            d_chunks.append(ch)

    overflow = ""
    slots: list[str] = [""] * p_count
    if length > p_count:
        overflow = "".join(d_chunks[: length - p_count])
        for k in range(p_count):
            slots[k] = d_chunks[length - p_count + k]
    else:
        pad = p_count - length
        for k in range(pad):
            slots[k] = " " if tokens[d_positions[k]].text == "?" else ""
        for k in range(length):
            slots[pad + k] = d_chunks[k]

    out: list[str] = []
    slot_idx = 0
    for tok in tokens:
        if tok.kind == "digit":
            if slot_idx == 0 and overflow:
                out.append(overflow)
            out.append(slots[slot_idx])
            slot_idx += 1
        else:
            out.append(tok.text)
    return "".join(out)


def _nf_render_frac_tokens(tokens: tuple[_NfToken, ...], frac_digits: str) -> str:
    """Fill fractional placeholders left-to-right, trimming trailing `#`/`?` zeros."""
    d_positions = [i for i, t in enumerate(tokens) if t.kind == "digit"]
    f_count = len(d_positions)
    last_req = -1
    for k in range(f_count - 1, -1, -1):
        if tokens[d_positions[k]].text == "0" or frac_digits[k] != "0":
            last_req = k
            break

    out: list[str] = []
    slot_idx = 0
    for tok in tokens:
        if tok.kind == "digit":
            if slot_idx <= last_req:
                out.append(frac_digits[slot_idx])
            elif tok.text == "?":
                out.append(" ")
            slot_idx += 1
        else:
            out.append(tok.text)
    return "".join(out)


def _nf_quantize_decimal(value: Decimal, decimals: int) -> Decimal:
    """Round *value* to *decimals* places using Excel's half-away-from-zero rule."""
    # Ensure sufficient precision even for very large exponents (e.g. 1e30).
    needed_prec = (
        max(28, abs(value.adjusted()) + decimals + 20) if value != 0 else max(28, decimals + 20)
    )
    with localcontext() as ctx:
        ctx.prec = needed_prec
        return value.quantize(Decimal(1).scaleb(-decimals), rounding="ROUND_HALF_UP")


def _nf_split_decimal(rounded: Decimal, frac_count: int) -> tuple[str, str]:
    """Return `(int_digits, frac_digits)` for a non-negative quantized `Decimal`."""
    text = f"{rounded:f}"
    if frac_count == 0:
        return text, ""
    int_part, _, frac_part = text.partition(".")
    return int_part, frac_part.ljust(frac_count, "0")[:frac_count]


def _nf_format_fixed(abs_val: Decimal, spec: _NfNumericSpec) -> tuple[str, bool]:
    """Format non-negative *abs_val* with *spec*; return `(text, is_zero)`."""
    scale_exp = 2 * spec.percent_count - 3 * spec.scale_commas
    scaled = abs_val.scaleb(scale_exp) if scale_exp else abs_val
    rounded = _nf_quantize_decimal(scaled, spec.frac_placeholder_count)
    int_digits, frac_digits = _nf_split_decimal(rounded, spec.frac_placeholder_count)
    int_text = _nf_render_int_tokens(spec.int_tokens, int_digits, use_grouping=spec.use_grouping)
    if spec.has_dot:
        frac_text = _nf_render_frac_tokens(spec.frac_tokens, frac_digits)
        return f"{int_text}.{frac_text}", rounded == 0
    return int_text, rounded == 0


def _nf_format_sci(
    abs_val: Decimal,
    mantissa_spec: _NfNumericSpec,
    exp_spec: _NfNumericSpec,
    *,
    always_plus: bool,
) -> tuple[str, bool]:
    """Format non-negative *abs_val* in scientific or engineering notation."""
    scale_exp = 2 * (mantissa_spec.percent_count + exp_spec.percent_count) - 3 * (
        mantissa_spec.scale_commas + exp_spec.scale_commas
    )
    scaled = abs_val.scaleb(scale_exp) if scale_exp else abs_val
    int_slots = mantissa_spec.int_placeholder_count
    frac_slots = mantissa_spec.frac_placeholder_count
    engineering = int_slots > 1 and mantissa_spec.has_int_hash_or_q

    if scaled == 0:
        exp = 0
        rounded_mantissa = _nf_quantize_decimal(Decimal(0), frac_slots)
    else:
        adjusted = scaled.adjusted()
        if engineering:
            exp = (adjusted // int_slots) * int_slots
            step = int_slots
        else:
            exp = adjusted - (int_slots - 1)
            step = 1
        mantissa = scaled.scaleb(-exp)
        rounded_mantissa = _nf_quantize_decimal(mantissa, frac_slots)
        overflow_limit = Decimal(10) ** int_slots
        if rounded_mantissa >= overflow_limit:
            exp += step
            rounded_mantissa = _nf_quantize_decimal(scaled.scaleb(-exp), frac_slots)

    int_digits, frac_digits = _nf_split_decimal(rounded_mantissa, frac_slots)
    int_text = _nf_render_int_tokens(
        mantissa_spec.int_tokens, int_digits, use_grouping=mantissa_spec.use_grouping
    )
    if mantissa_spec.has_dot:
        frac_text = _nf_render_frac_tokens(mantissa_spec.frac_tokens, frac_digits)
        mantissa_text = f"{int_text}.{frac_text}"
    else:
        mantissa_text = int_text

    exp_sign = "-" if exp < 0 else ("+" if always_plus else "")
    exp_digits = str(abs(exp))
    exp_text = _nf_render_int_tokens(exp_spec.int_tokens, exp_digits, use_grouping=False)
    return f"{mantissa_text}E{exp_sign}{exp_text}", rounded_mantissa == 0


def _nf_format_fraction(abs_val: Decimal, spec: _NfFractionSpec) -> tuple[str, bool]:
    """Format non-negative *abs_val* using a fraction layout."""
    scale_exp = 2 * spec.percent_count - 3 * spec.scale_commas
    scaled = abs_val.scaleb(scale_exp) if scale_exp else abs_val

    if spec.has_int_part:
        int_part = int(scaled.to_integral_value(rounding="ROUND_FLOOR"))
        rem = scaled - Decimal(int_part)
    else:
        int_part = 0
        rem = scaled

    if spec.fixed_denom is not None:
        denom = spec.fixed_denom
        num = int(_nf_quantize_decimal(rem * Decimal(denom), 0))
        if spec.has_int_part and num >= denom:
            int_part += num // denom
            num %= denom
    else:
        frac = Fraction(rem).limit_denominator(spec.max_denom)
        num = frac.numerator
        denom = frac.denominator
        if spec.has_int_part and num >= denom:
            int_part += num // denom
            num %= denom

    is_zero = int_part == 0 and num == 0
    int_text = (
        _nf_render_int_tokens(spec.int_tokens, str(int_part), use_grouping=spec.use_grouping)
        if spec.has_int_part
        else ""
    )
    sep_text = "".join(t.text for t in spec.sep_tokens)
    trail_text = "".join(t.text for t in spec.trailing_tokens)

    if spec.has_int_part and num == 0:
        # Suppress zero fraction part; replace `?` slots and `/` with spaces when `?` is used.
        has_q = any(t.text == "?" for t in spec.num_tokens) or any(
            t.kind == "digit" and t.text == "?" for t in spec.denom_tokens
        )
        if has_q:
            num_blank = "".join(" " if t.text == "?" else "" for t in spec.num_tokens)
            denom_blank = "".join(
                " " if (t.kind in ("lit", "lit_digit") or t.text == "?") else ""
                for t in spec.denom_tokens
            )
            sep_blank = " " * len(sep_text)
            return f"{int_text}{sep_blank}{num_blank} {denom_blank}{trail_text}", is_zero
        return f"{int_text}{trail_text}", is_zero

    num_text = _nf_render_int_tokens(spec.num_tokens, str(num), use_grouping=False)
    if spec.fixed_denom is not None:
        denom_text = str(denom)
    else:
        # Excel left-aligns variable denominators for `?` (right-padded spaces) or trims `#`.
        d_str = str(denom)
        d_len = len(spec.denom_tokens)
        if len(d_str) < d_len and any(t.text == "?" for t in spec.denom_tokens):
            denom_text = d_str + " " * (d_len - len(d_str))
        else:
            denom_text = _nf_render_int_tokens(spec.denom_tokens, d_str, use_grouping=False)
    return f"{int_text}{sep_text}{num_text}/{denom_text}{trail_text}", is_zero


def _nf_serial_to_ymd_weekday(serial_days: int) -> tuple[int, int, int, int]:
    """Convert non-negative Excel integer day serial to `(year, month, day, weekday)`.

    Handles Excel's 1900 date system including serial `0` (`1900-01-00`) and
    the Lotus 1-2-3 leap-year bug at serial `60` (`1900-02-29`).
    `weekday` is `0=Saturday .. 6=Friday` (`serial_days % 7`).
    """
    weekday = serial_days % 7
    if serial_days == 0:
        return 1900, 1, 0, weekday
    if serial_days < 60:
        d = _NF_EPOCH_PRE_BUG + timedelta(days=serial_days)
        return d.year, d.month, d.day, weekday
    if serial_days == 60:
        return 1900, 2, 29, weekday
    d = _NF_EPOCH_POST_BUG + timedelta(days=serial_days)
    return d.year, d.month, d.day, weekday


def _nf_format_date(value: float, spec: _NfDateSpec) -> str | XlError:
    """Format an Excel serial number using a compiled date/time section.

    Rounds total seconds once to `spec.fsec_digits` (nearest second when no
    fractional seconds are displayed) before splitting date and time fields,
    keeping `yyyy-mm-dd`, `hh:mm`, and `hh:mm:ss` on one consistent clock.
    """
    if not math.isfinite(value) or value < 0.0 or value >= _NF_MAX_DATE_SERIAL:
        return XlError.VALUE

    dec_serial = Decimal(f"{value:.15g}")
    total_sec_dec = dec_serial * Decimal(86400)
    rounded_sec = _nf_quantize_decimal(total_sec_dec, spec.fsec_digits)
    total_int_sec = int(rounded_sec.to_integral_value(rounding="ROUND_FLOOR"))
    serial_days, rem_sec = divmod(total_int_sec, 86400)
    if serial_days >= int(_NF_MAX_DATE_SERIAL):
        return XlError.VALUE
    fsec_str = _nf_split_decimal(rounded_sec, spec.fsec_digits)[1] if spec.fsec_digits > 0 else ""

    year, month, day, weekday = _nf_serial_to_ymd_weekday(serial_days)
    hour24, rem = divmod(rem_sec, 3600)
    minute, second = divmod(rem, 60)
    hour12 = hour24 % 12
    if hour12 == 0:
        hour12 = 12
    is_pm = hour24 >= 12

    out: list[str] = []
    for tok in spec.tokens:
        if tok.kind == "lit":
            out.append(tok.text)
            continue
        code = tok.text
        if code == "yyyy":
            out.append(f"{year:04d}")
        elif code == "yy":
            out.append(f"{year % 100:02d}")
        elif code == "mon":
            out.append(str(month))
        elif code == "mmon":
            out.append(f"{month:02d}")
        elif code == "mmm":
            out.append(_NF_MONTH_ABBRS[month])
        elif code == "mmmm":
            out.append(_NF_MONTH_NAMES[month])
        elif code == "mmmmm":
            out.append(_NF_MONTH_NAMES[month][0])
        elif code == "d":
            out.append(str(day))
        elif code == "dd":
            out.append(f"{day:02d}")
        elif code == "ddd":
            out.append(_NF_WEEKDAY_ABBRS[weekday])
        elif code == "dddd":
            out.append(_NF_WEEKDAY_NAMES[weekday])
        elif code == "h":
            out.append(str(hour12 if spec.has_ampm else hour24))
        elif code == "hh":
            out.append(f"{(hour12 if spec.has_ampm else hour24):02d}")
        elif code == "min":
            out.append(str(minute))
        elif code == "mmin":
            out.append(f"{minute:02d}")
        elif code == "s":
            out.append(str(second))
        elif code == "ss":
            out.append(f"{second:02d}")
        elif code.startswith("fsec:"):
            width = int(code[5:])
            out.append(f".{fsec_str[:width]}")
        elif code.startswith("ampm:"):
            am_txt, pm_txt = code[5:].split("/", 1)
            out.append(pm_txt if is_pm else am_txt)
        elif code.startswith("eh:"):
            width = int(code[3:])
            out.append(str(total_int_sec // 3600).zfill(width))
        elif code.startswith("em:"):
            width = int(code[3:])
            out.append(str(total_int_sec // 60).zfill(width))
        elif code.startswith("es:"):
            width = int(code[3:])
            out.append(str(total_int_sec).zfill(width))
    return "".join(out)


def _nf_split_numeric_and_text_sections(
    sections: tuple[_NfSection, ...],
) -> tuple[tuple[_NfSection, ...], _NfSection | None]:
    """Split compiled sections into `(numeric_sections, text_section)`.

    In 2- and 3-section formats, a trailing unconditional `@` section (such as
    `h:mm;@` or `0.00;@`) acts as the text section rather than a numeric slot.
    """
    count = len(sections)
    if count == 4:
        return sections[:3], sections[3]
    if count in (2, 3) and sections[-1].kind == "text" and sections[-1].condition is None:
        return sections[:-1], sections[-1]
    if count == 1 and sections[0].kind == "text":
        return sections, sections[0]
    return sections, None


def _nf_select_numeric_section(
    sections: tuple[_NfSection, ...], value: float
) -> tuple[_NfSection, bool] | None:
    """Select the section for numeric *value* and whether to prepend `-` if negative.

    Returns `(section, auto_minus)` or `None` if no conditional section matched.
    """
    has_conditions = any(s.condition is not None for s in sections)
    if not has_conditions:
        count = len(sections)
        if count == 1:
            return sections[0], value < 0
        if count == 2:
            if value < 0:
                return sections[1], False
            return sections[0], False
        # 3 sections: pos ; neg ; zero
        if value > 0:
            return sections[0], False
        if value < 0:
            return sections[1], False
        return sections[2], False

    for sec in sections:
        if sec.condition is not None:
            if _nf_condition_matches(sec.condition, value):
                suppress_minus = value < 0 and _nf_condition_is_strictly_negative(sec.condition)
                return sec, (value < 0 and not suppress_minus)
        else:
            # First unconditional section acts as the fallback ("else") branch.
            return sec, value < 0
    return None


def _nf_format_section_for_number(
    sec: _NfSection, value: float, *, auto_minus: bool
) -> str | XlError:
    """Render *value* using a single compiled section."""
    if sec.kind == "empty":
        return ""

    if sec.kind == "date":
        assert sec.date_spec is not None
        return _nf_format_date(value, sec.date_spec)

    if sec.kind == "general":
        gen = format_general_number(abs(value) if value < 0 else value)
        body = "".join(gen if t.kind == "general" else t.text for t in sec.tokens)
        return f"-{body}" if auto_minus and value != 0 else body

    if sec.kind == "text":
        gen = format_general_number(value)
        return "".join(gen if t.kind == "at" else t.text for t in sec.tokens)

    if sec.kind == "literal":
        body = "".join(t.text for t in sec.tokens)
        return f"-{body}" if auto_minus and value != 0 else body

    abs_dec = Decimal(f"{abs(value):.15g}")
    if sec.kind == "fixed":
        assert sec.numeric is not None
        body, is_zero = _nf_format_fixed(abs_dec, sec.numeric)
    elif sec.kind == "sci":
        assert sec.numeric is not None and sec.exp_numeric is not None
        body, is_zero = _nf_format_sci(
            abs_dec,
            sec.numeric,
            sec.exp_numeric,
            always_plus=sec.exp_always_plus,
        )
    elif sec.kind == "fraction":
        assert sec.fraction is not None
        body, is_zero = _nf_format_fraction(abs_dec, sec.fraction)
    else:
        return format_general_number(value)

    if auto_minus and not is_zero:
        return f"-{body}"
    return body


def _nf_format_section_for_text(sec: _NfSection, text: str) -> str:
    """Render a non-numeric string *text* with a text section."""
    if sec.kind == "empty":
        return ""
    if sec.kind == "text":
        return "".join(text if t.kind == "at" else t.text for t in sec.tokens)
    if sec.kind == "general":
        return "".join(text if t.kind == "general" else t.text for t in sec.tokens)
    if sec.kind == "literal":
        return "".join(t.text for t in sec.tokens)
    return text


def format_excel_text(value: float | str | bool, format_text: str) -> str | XlError:
    """Format a coerced number, boolean, or non-numeric text value with an Excel format string.

    Args:
        value: A numeric value (`float`), boolean (`bool`), or non-numeric string (`str`).
        format_text: Excel custom number format code string.

    Returns:
        Formatted string, `XlError.NUM` for non-finite floats, or `XlError.VALUE`
        if `format_text` is syntactically invalid, no conditional section matches,
        or a date format is applied to an out-of-range serial number.
    """
    sections = _nf_parse_format(format_text)
    if sections is None:
        return XlError.VALUE

    if isinstance(value, bool):
        return "TRUE" if value else "FALSE"

    numeric_sections, text_section = _nf_split_numeric_and_text_sections(sections)

    if isinstance(value, str):
        if text_section is not None:
            return _nf_format_section_for_text(text_section, value)
        return value

    num = float(value)
    if not math.isfinite(num):
        return XlError.NUM

    selected = _nf_select_numeric_section(numeric_sections, num)
    if selected is None:
        return XlError.VALUE
    sec, auto_minus = selected
    return _nf_format_section_for_number(sec, num, auto_minus=auto_minus)
