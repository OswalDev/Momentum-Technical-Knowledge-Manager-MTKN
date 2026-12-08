"""Build a SQLite database from the MTKM Access DDL.

The schema, the indexes and the relations in this repository describe an Access
database. This module turns them into an executable SQLite database so the
pre-flight can prove three things without the ACE engine:

  * every CREATE TABLE statement is syntactically valid and refers only to
    defined types;
  * the DAO relations in database/relationships/relationships.psd1 name columns
    and tables that actually exist;
  * the seed rows satisfy every foreign key, because SQLite is asked to enforce
    them.

Relations are injected as FOREIGN KEY clauses rather than checked afterwards.
Access applies them through DAO at build time, so a relation that references a
misspelled column is a build failure; reproducing that as a CREATE TABLE failure
keeps the same failure mode.
"""

from __future__ import annotations

import re

import access_sql

__all__ = [
    "SchemaError",
    "translate_tables",
    "translate_indexes",
    "inject_foreign_keys",
    "column_names",
]


class SchemaError(Exception):
    """Raised when a schema artefact cannot be translated or is inconsistent."""


_NON_COLUMN_PREFIXES = re.compile(
    r"^(CONSTRAINT|PRIMARY\s+KEY|FOREIGN\s+KEY|UNIQUE|CHECK)\b", re.IGNORECASE
)


def translate_tables(ddl_sql: str) -> list:
    """Translate every CREATE TABLE in ``ddl_sql``.

    Returns a list of ``(table_name, sql)`` in file order.
    """
    tables = []
    for statement in access_sql.split_batches(ddl_sql):
        table, sql, error = access_sql.translate_ddl(statement)
        if error:
            raise SchemaError("{0}: {1}".format(error, _preview(statement)))
        tables.append((table, sql))
    if not tables:
        raise SchemaError("the DDL script contains no CREATE TABLE statement")
    return tables


def translate_indexes(index_sql: str) -> list:
    """Translate every CREATE INDEX in ``index_sql``, in file order."""
    indexes = []
    for statement in access_sql.split_batches(index_sql):
        sql, error = access_sql.translate_index(statement)
        if error:
            raise SchemaError("{0}: {1}".format(error, _preview(statement)))
        indexes.append(sql)
    return indexes


def inject_foreign_keys(sql: str, table: str, relations: list) -> tuple:
    """Add FOREIGN KEY clauses for every relation owned by ``table``.

    Returns ``(sql, applied_relation_names)``. A relation whose columns do not
    exist in the table is reported to the caller rather than silently dropped,
    because that is the class of mistake the pre-flight exists to catch.
    """
    clauses = []
    applied = []
    for relation in relations:
        if str(relation.get("Table", "")).lower() != table.lower():
            continue
        for mapping in relation.get("Fields", []):
            column = mapping.get("Name")
            foreign_column = mapping.get("ForeignName")
            foreign_table = relation.get("ForeignTable")
            clauses.append(
                "FOREIGN KEY ({0}) REFERENCES {1}({2})".format(
                    column, foreign_table, foreign_column
                )
            )
        applied.append(str(relation.get("Name")))

    if not clauses:
        return sql, applied

    closing = sql.rstrip().rfind(")")
    if closing == -1:
        raise SchemaError("cannot append a foreign key to: {0}".format(_preview(sql)))
    head = sql.rstrip()[:closing].rstrip()
    return head + ", " + ", ".join(clauses) + ")", applied


def column_names(create_table_sql: str) -> list:
    """Return the column names declared by a translated CREATE TABLE."""
    match = re.match(
        r"^CREATE\s+TABLE\s+\w+\s*\((.*)\)$",
        create_table_sql.strip(),
        re.IGNORECASE | re.DOTALL,
    )
    if not match:
        raise SchemaError("not a CREATE TABLE statement: {0}".format(_preview(create_table_sql)))

    definitions = access_sql._split_top_level(match.group(1), ",")
    names = []
    for definition in definitions:
        entry = definition.strip()
        if not entry or _NON_COLUMN_PREFIXES.match(entry):
            continue
        name_match = re.match(r"^(\w+)\s+", entry)
        if name_match:
            names.append(name_match.group(1))
    return names


def _preview(text: str, limit: int = 180) -> str:
    collapsed = re.sub(r"\s+", " ", text).strip()
    if len(collapsed) <= limit:
        return collapsed
    return collapsed[:limit] + "..."
