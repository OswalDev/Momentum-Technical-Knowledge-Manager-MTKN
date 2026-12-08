"""Translate the Access SQL dialect used by MTKM into SQLite.

Why this exists
---------------
The application is an Access database. Every artefact that defines it - the DDL,
the indexes, the relations, the saved queries - is authored in Access SQL, which
cannot be executed without the ACE engine. That engine is not present on every
build machine (it is not on the machine this pre-flight was written for), so
without an alternative the first time any of that SQL runs is when a developer
with Access installed runs the build.

This module closes that gap for the subset of the dialect the project actually
uses. It is deliberately narrow: it translates what MTKM writes, and reports
anything it does not recognise instead of guessing, so an unsupported construct
fails the pre-flight rather than silently changing a query's meaning.

Nothing here is on the application's runtime path. It exists so the source SQL
is executed and its results inspected before a single Access install.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

__all__ = [
    "Translation",
    "TranslationError",
    "strip_comments",
    "split_batches",
    "translate_query",
    "translate_ddl",
    "translate_index",
]


class TranslationError(Exception):
    """Raised when a statement uses a construct this translator cannot express."""


# Literal delimiters in Access SQL.
_SINGLE_QUOTE = "'"
_DOUBLE_QUOTE = '"'
_HASH = "#"

# Placeholder used to hide string literals while the code around them is
# rewritten with regular expressions. The delimiters are control characters that
# cannot appear in SQL the project writes.
_SENTINEL = "\x01{}\x01"
_SENTINEL_PATTERN = re.compile("\x01(\\d+)\x01")

# Functions that exist in Access but have no SQLite equivalent worth guessing at.
_UNSUPPORTED_FUNCTIONS = (
    "Format",
    "DLookup",
    "DCount",
    "DSum",
    "DAvg",
    "DMin",
    "DMax",
    "Partition",
    "Switch",
    "Choose",
    "DateSerial",
    "TimeSerial",
    "WeekdayName",
    "MonthName",
)


@dataclass
class Translation:
    """The outcome of translating one Access statement."""

    sql: str
    parameters: list = field(default_factory=list)
    unsupported: list = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.unsupported


# ---------------------------------------------------------------------------
# Lexical helpers
# ---------------------------------------------------------------------------


def strip_comments(sql: str) -> str:
    """Remove ``--`` line comments and ``/* */`` block comments.

    Quote-aware: a comment marker inside a string literal is left alone, which
    matters because the seed prose and the query text both contain hyphens.
    """
    output = []
    index = 0
    length = len(sql)
    while length - index > 0:
        char = sql[index]
        nxt = sql[index + 1] if length - index > 1 else ""

        if char in (_SINGLE_QUOTE, _DOUBLE_QUOTE, _HASH):
            end = _scan_literal(sql, index)
            output.append(sql[index:end])
            index = end
            continue

        if char == "-" and nxt == "-":
            end = sql.find("\n", index)
            index = length if end == -1 else end
            continue

        if char == "/" and nxt == "*":
            end = sql.find("*/", index + 2)
            if end == -1:
                raise TranslationError("unterminated block comment")
            # Keep the newline so line numbers in diagnostics stay meaningful.
            output.append("\n")
            index = end + 2
            continue

        output.append(char)
        index += 1

    return "".join(output)


def _scan_literal(sql: str, start: int) -> int:
    """Return the index just past the literal that begins at ``start``."""
    delimiter = sql[start]
    index = start + 1
    length = len(sql)
    while length - index > 0:
        if sql[index] == delimiter:
            # A doubled delimiter is an escaped delimiter, not the end.
            if length - index > 1 and sql[index + 1] == delimiter:
                index += 2
                continue
            return index + 1
        index += 1
    raise TranslationError(
        "unterminated literal starting at offset {0}".format(start)
    )


def split_batches(sql: str) -> list:
    """Split a script into statements on lines holding only ``GO``.

    Mirrors Split-MtkmSqlBatch in scripts/lib/Mtkm.Common.ps1: the project writes
    SQL Server style batch separators because Access SQL has none.
    """
    statements = []
    buffer = []
    for line in sql.splitlines():
        if re.match(r"^\s*GO\s*$", line, re.IGNORECASE):
            text = "\n".join(buffer).strip()
            if text:
                statements.append(text)
            buffer = []
            continue
        buffer.append(line)
    tail = "\n".join(buffer).strip()
    if tail:
        statements.append(tail)

    # Comments are removed per statement, exactly as Split-MtkmSqlBatch and
    # Remove-MtkmSqlComments are used together by the build. Without this a
    # script's leading file header would arrive as its first "statement".
    cleaned = []
    for statement in statements:
        body = strip_comments(statement).strip()
        while body.endswith(";"):
            body = body[:-1].rstrip()
        if body:
            cleaned.append(body)
    return cleaned


def _normalise_literal(text: str) -> str:
    """Convert an Access literal to a SQLite string literal."""
    delimiter = text[0]
    inner = text[1:-1]
    if delimiter == _SINGLE_QUOTE:
        return text
    if delimiter == _DOUBLE_QUOTE:
        inner = inner.replace('""', '"')
    # Access date literals (#2026-12-08#) become ordinary strings: SQLite stores
    # dates as ISO text, which is exactly how this pre-flight writes them.
    return "'" + inner.replace("'", "''") + "'"


def _embalm(sql: str) -> tuple:
    """Replace each literal with a sentinel and return (code, literals)."""
    literals = []
    code = []
    index = 0
    length = len(sql)
    while length - index > 0:
        char = sql[index]
        if char in (_SINGLE_QUOTE, _DOUBLE_QUOTE, _HASH):
            end = _scan_literal(sql, index)
            literals.append(_normalise_literal(sql[index:end]))
            code.append(_SENTINEL.format(len(literals) - 1))
            index = end
            continue
        code.append(char)
        index += 1
    return "".join(code), literals


def _restore(code: str, literals: list, wildcard: bool) -> str:
    """Put the literals back, optionally converting Access wildcards."""

    def replace(match):
        literal = literals[int(match.group(1))]
        if wildcard and len(literal) >= 2:
            inner = literal[1:-1]
            if "*" in inner or "?" in inner:
                inner = inner.replace("*", "%").replace("?", "_")
                literal = "'" + inner + "'"
        return literal

    return _SENTINEL_PATTERN.sub(replace, code)


# ---------------------------------------------------------------------------
# Structural helpers
# ---------------------------------------------------------------------------


def _find_matching_paren(text: str, open_index: int) -> int:
    depth = 0
    for index in range(open_index, len(text)):
        char = text[index]
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
            if depth == 0:
                return index
    raise TranslationError("unbalanced parentheses")


def _split_top_level(text: str, separator: str) -> list:
    """Split on ``separator`` outside parentheses and quotes."""
    parts = []
    buffer = []
    depth = 0
    index = 0
    length = len(text)
    while length - index > 0:
        char = text[index]
        if char in (_SINGLE_QUOTE, _DOUBLE_QUOTE):
            end = _scan_literal(text, index)
            buffer.append(text[index:end])
            index = end
            continue
        if char == "(":
            depth += 1
        elif char == ")":
            depth -= 1
        elif char == separator and depth == 0:
            parts.append("".join(buffer))
            buffer = []
            index += 1
            continue
        buffer.append(char)
        index += 1
    parts.append("".join(buffer))
    return parts


def _find_function_call(text: str, names, start: int = 0):
    """Locate the next call to any of ``names``; returns a regex match or None."""
    pattern = r"\b(" + "|".join(names) + r")\s*\("
    return re.compile(pattern, re.IGNORECASE).search(text, start)


def _expand_functions(code: str) -> str:
    """Rewrite IIf and Nz, innermost first.

    IIf becomes a CASE expression and Nz becomes COALESCE. Both take arguments
    that may themselves contain a call, so each argument is expanded before the
    replacement is emitted.
    """
    result = []
    index = 0
    length = len(code)
    while length - index > 0:
        match = _find_function_call(code, ("IIf", "Nz"), index)
        if not match:
            result.append(code[index:])
            break

        result.append(code[index:match.start()])
        name = match.group(1).lower()
        open_index = match.end() - 1
        close_index = _find_matching_paren(code, open_index)
        arguments = _split_top_level(code[open_index + 1:close_index], ",")
        arguments = [_expand_functions(argument) for argument in arguments]

        if name == "iif":
            if len(arguments) != 3:
                raise TranslationError(
                    "IIf expects 3 arguments, found {0}".format(len(arguments))
                )
            condition, when_true, when_false = (
                argument.strip() for argument in arguments
            )
            result.append(
                "(CASE WHEN {0} THEN {1} ELSE {2} END)".format(
                    condition, when_true, when_false
                )
            )
        else:
            if len(arguments) != 2:
                raise TranslationError(
                    "Nz expects 2 arguments, found {0}".format(len(arguments))
                )
            value, replacement = (argument.strip() for argument in arguments)
            result.append("COALESCE({0}, {1})".format(value, replacement))

        index = close_index + 1

    return "".join(result)


# ---------------------------------------------------------------------------
# Statement level rewrites
# ---------------------------------------------------------------------------

_DATE_NOW = "DATE('now','localtime')"
_DATE_TIME_NOW = "DATETIME('now','localtime')"

_IDENTIFIER = r"[A-Za-z_][A-Za-z0-9_]*(?:\.[A-Za-z_][A-Za-z0-9_]*)?"

# A date-valued operand is either a column reference or a DATE(...) call left
# behind by DateValue(). Allowing the call tail is what lets
# "Date() - DateValue(x)" be read as a difference of two dates instead of a
# difference between a date and a bare identifier.
_DATE_OPERAND = r"(?:" + _IDENTIFIER + r"(?:\s*\([^()]*\))?)"

# Access arithmetic on a date is measured in days. Date() + 30 becomes a SQLite
# date modifier, and the difference of two dates becomes a julianday delta.
_DATE_PLUS_DAYS = re.compile(r"\bDate\s*\(\s*\)\s*\+\s*(\d+)", re.IGNORECASE)
_DATE_MINUS_DAYS = re.compile(r"\bDate\s*\(\s*\)\s*-\s*(\d+)", re.IGNORECASE)
_IDENTIFIER_MINUS_DATE = re.compile(
    r"(?P<left>" + _DATE_OPERAND + r")\s*-\s*Date\s*\(\s*\)", re.IGNORECASE
)
_DATE_MINUS_IDENTIFIER = re.compile(
    r"\bDate\s*\(\s*\)\s*-\s*(?P<right>" + _DATE_OPERAND + r")", re.IGNORECASE
)

# Access extracts the date part of a value with DateValue(). Every date this
# schema stores is already a date, so SQLite's DATE() is exact.
_DATE_VALUE_CALL = re.compile(r"\bDateValue\s*\(", re.IGNORECASE)

# Seconds per unit for DateDiff. Access returns a truncated count, which the
# CAST to INTEGER reproduces.
_DATEDIFF_SECONDS_PER_UNIT = {
    "s": 86400,
    "n": 1440,
    "h": 24,
    "d": 1,
}
_DATE_CALL = re.compile(r"\bDate\s*\(\s*\)", re.IGNORECASE)
_NOW_CALL = re.compile(r"\bNow\s*\(\s*\)", re.IGNORECASE)

_TOP = re.compile(r"\bSELECT\s+TOP\s+(\d+)\b", re.IGNORECASE)
_BRACKETED = re.compile(r"\[([^\]]+)\]")

# Direct renames where the argument list is already compatible.
_FUNCTION_RENAMES = (
    (re.compile(r"\bLen\s*\(", re.IGNORECASE), "LENGTH("),
    (re.compile(r"\bTrim\s*\(", re.IGNORECASE), "TRIM("),
    (re.compile(r"\bUCase\s*\(", re.IGNORECASE), "UPPER("),
    (re.compile(r"\bLCase\s*\(", re.IGNORECASE), "LOWER("),
    (re.compile(r"\bMid\s*\(", re.IGNORECASE), "SUBSTR("),
    (re.compile(r"\bInStr\s*\(", re.IGNORECASE), "INSTR("),
)

_PARAMETERS_HEADER = re.compile(r"^\s*PARAMETERS\b", re.IGNORECASE)


def _translate_code(code: str, parameter_names: dict) -> tuple:
    """Translate the literal-free part of a statement.

    Returns the translated code plus the parameter names it bound. Literals are
    still sentinels at this point, so every regular expression below can ignore
    quoting entirely.
    """
    bound = []

    # DateValue() is folded in first so every date-valued operand below has the
    # same shape.
    code = _DATE_VALUE_CALL.sub("DATE(", code)

    # Order matters: date arithmetic is recognised while Date() is still spelled
    # the Access way.
    code = _DATE_PLUS_DAYS.sub(
        lambda m: "DATE('now','localtime','+{0} days')".format(m.group(1)), code
    )
    code = _DATE_MINUS_DAYS.sub(
        lambda m: "DATE('now','localtime','-{0} days')".format(m.group(1)), code
    )
    code = _IDENTIFIER_MINUS_DATE.sub(
        lambda m: "CAST(julianday({0}) - julianday({1}) AS INTEGER)".format(
            m.group("left"), _DATE_NOW
        ),
        code,
    )
    code = _DATE_MINUS_IDENTIFIER.sub(
        lambda m: "CAST(julianday({0}) - julianday({1}) AS INTEGER)".format(
            _DATE_NOW, m.group("right")
        ),
        code,
    )
    code = _DATE_CALL.sub(_DATE_NOW, code)
    code = _NOW_CALL.sub(_DATE_TIME_NOW, code)

    code = _expand_functions(code)

    for pattern, replacement in _FUNCTION_RENAMES:
        code = pattern.sub(replacement, code)

    # Access booleans. The pre-flight stores them as 1/0, and Access itself uses
    # -1/0, so comparisons are normalised to the numeric form used here.
    code = re.sub(r"\bTrue\b", "1", code, flags=re.IGNORECASE)
    code = re.sub(r"\bFalse\b", "0", code, flags=re.IGNORECASE)

    code = re.sub(r"\bDISTINCTROW\b", "DISTINCT", code, flags=re.IGNORECASE)

    limit = None
    top = _TOP.search(code)
    if top:
        limit = int(top.group(1))
        code = code[:top.start()] + "SELECT" + code[top.end():]

    def replace_bracketed(match):
        name = match.group(1).strip()
        canonical = parameter_names.get(name.lower())
        if canonical is not None:
            if canonical not in bound:
                bound.append(canonical)
            return ":" + canonical
        # Anything else is an identifier Access let the author bracket.
        return '"' + name.replace('"', '""') + '"'

    code = _BRACKETED.sub(replace_bracketed, code)

    if limit is not None:
        code = code.rstrip() + " LIMIT {0}".format(limit)

    return code, bound


def _expand_datediff(sql: str) -> str:
    """Rewrite DateDiff(unit, start, end) as a julianday difference.

    This runs on the fully restored statement, so the interval argument is a
    readable string literal rather than a sentinel, and the arguments are split
    with the quote-aware splitter so a nested expression cannot confuse it.
    """
    pattern = re.compile(r"\bDateDiff\s*\(", re.IGNORECASE)
    result = []
    index = 0
    length = len(sql)
    while length - index > 0:
        match = pattern.search(sql, index)
        if not match:
            result.append(sql[index:])
            break

        result.append(sql[index:match.start()])
        open_index = match.end() - 1
        close_index = _find_matching_paren(sql, open_index)
        arguments = _split_top_level(sql[open_index + 1:close_index], ",")
        if len(arguments) != 3:
            raise TranslationError(
                "DateDiff expects 3 arguments, found {0}".format(len(arguments))
            )

        unit = arguments[0].strip().strip("'").strip('"').lower()
        factor = _DATEDIFF_SECONDS_PER_UNIT.get(unit)
        if factor is None:
            raise TranslationError(
                "DateDiff interval '{0}' has no SQLite equivalent".format(unit)
            )

        start = _expand_datediff(arguments[1]).strip()
        end = _expand_datediff(arguments[2]).strip()
        result.append(
            "CAST((julianday({0}) - julianday({1})) * {2} AS INTEGER)".format(
                end, start, factor
            )
        )
        index = close_index + 1

    return "".join(result)


def translate_query(sql: str, parameter_names=None) -> Translation:
    """Translate one Access SELECT statement into SQLite.

    ``parameter_names`` maps a lower-cased parameter name to its declared
    spelling, so ``[SearchText]`` becomes ``:SearchText`` rather than an
    identifier.
    """
    names = {key.lower(): value for key, value in (parameter_names or {}).items()}

    text = strip_comments(sql).strip()
    while text.endswith(";"):
        text = text[:-1].rstrip()

    # A PARAMETERS clause is a type declaration, not part of the statement.
    if _PARAMETERS_HEADER.match(text):
        end = text.find(";")
        if end == -1:
            raise TranslationError(
                "PARAMETERS clause is not terminated by a semicolon"
            )
        header = text[:end]
        for name in re.findall(r"\[([^\]]+)\]", header):
            canonical = names.get(name.strip().lower(), name.strip())
            names[name.strip().lower()] = canonical
        text = text[end + 1:].strip()
        while text.endswith(";"):
            text = text[:-1].rstrip()

    code, literals = _embalm(text)
    code, bound = _translate_code(code, names)

    wildcard = re.search(r"\bLIKE\b", code, re.IGNORECASE) is not None
    translated = _restore(code, literals, wildcard)
    translated = _expand_datediff(translated)

    unsupported = []
    for function in _UNSUPPORTED_FUNCTIONS:
        if re.search(r"\b" + function + r"\s*\(", translated, re.IGNORECASE):
            unsupported.append(function)

    return Translation(sql=translated, parameters=bound, unsupported=unsupported)


# ---------------------------------------------------------------------------
# DDL translation
# ---------------------------------------------------------------------------

_TYPE_MAP = (
    (re.compile(r"\bMEMO\b", re.IGNORECASE), "TEXT"),
    (re.compile(r"\bYESNO\b", re.IGNORECASE), "INTEGER"),
    (re.compile(r"\bDATETIME\b", re.IGNORECASE), "TEXT"),
    (re.compile(r"\bLONG\b", re.IGNORECASE), "INTEGER"),
    (re.compile(r"\bTEXT\s*\(\s*\d+\s*\)", re.IGNORECASE), "TEXT"),
    (re.compile(r"\bCURRENCY\b", re.IGNORECASE), "REAL"),
    (re.compile(r"\bDOUBLE\b", re.IGNORECASE), "REAL"),
)


def _single_line(statement: str) -> str:
    return re.sub(r"\s+", " ", statement).strip()


def translate_ddl(statement: str) -> tuple:
    """Translate one Access CREATE TABLE into SQLite.

    Returns ``(table_name, sql, error)``. Access puts the primary key in a table
    constraint and spells the identity column ``AUTOINCREMENT``; SQLite only
    autogenerates for the inline ``INTEGER PRIMARY KEY AUTOINCREMENT`` form, so
    the constraint is moved onto the column and the table constraint dropped.
    """
    body = _single_line(statement)
    match = re.match(
        r"^CREATE\s+TABLE\s+(\w+)\s*\((.*)\)$",
        body,
        re.IGNORECASE | re.DOTALL,
    )
    if not match:
        return None, None, "not a recognisable CREATE TABLE statement"

    table = match.group(1)
    inner = match.group(2)

    parts = _split_top_level(inner, ",")
    columns = []
    constraints = []
    identity_column = None

    for part in parts:
        entry = part.strip()
        if not entry:
            continue
        if re.match(
            r"^(CONSTRAINT|PRIMARY\s+KEY|FOREIGN\s+KEY|UNIQUE\b)",
            entry,
            re.IGNORECASE,
        ):
            primary = re.match(
                r"^CONSTRAINT\s+\w+\s+PRIMARY\s+KEY\s*\(\s*(\w+)\s*\)$",
                entry,
                re.IGNORECASE,
            )
            if primary:
                identity_column = primary.group(1)
                continue
            constraints.append(entry)
            continue

        name_match = re.match(r"^(\w+)\s+(.*)$", entry)
        if not name_match:
            return table, None, "unrecognised column definition: {0}".format(entry)
        column_name, column_type = name_match.group(1), name_match.group(2)
        if re.search(r"\bAUTOINCREMENT\b", column_type, re.IGNORECASE):
            identity_column = column_name
            columns.append(
                "{0} INTEGER PRIMARY KEY AUTOINCREMENT".format(column_name)
            )
            continue

        translated = column_type
        for pattern, replacement in _TYPE_MAP:
            translated = pattern.sub(replacement, translated)
        columns.append("{0} {1}".format(column_name, translated))

    if identity_column:
        # The table-level PRIMARY KEY for the identity column moved inline.
        constraints = [
            constraint
            for constraint in constraints
            if not re.match(
                r"^PRIMARY\s+KEY\s*\(\s*{0}\s*\)$".format(identity_column),
                constraint,
                re.IGNORECASE,
            )
        ]

    definitions = columns + constraints
    return table, "CREATE TABLE {0} ({1})".format(table, ", ".join(definitions)), None


def translate_index(statement: str) -> tuple:
    """Translate one Access CREATE INDEX into SQLite.

    Returns ``(sql, error)``. Access modifiers such as ``WITH DISALLOW NULL``
    have no SQLite equivalent; SQLite enforces uniqueness for non-null values
    and allows repeated nulls, which is the stricter of the two behaviours for
    this schema because every indexed key column is declared NOT NULL.
    """
    body = _single_line(statement)
    body = re.sub(
        r"\bWITH\s+(PRIMARY|DISALLOW\s+NULL|IGNORE\s+NULL)"
        r"(\s+(PRIMARY|DISALLOW\s+NULL|IGNORE\s+NULL))*",
        "",
        body,
        flags=re.IGNORECASE,
    )
    if not re.match(r"^CREATE\s+(UNIQUE\s+)?INDEX\b", body, re.IGNORECASE):
        return None, "not a recognisable CREATE INDEX statement"
    return body, None
