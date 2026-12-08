"""Access-free pre-flight for the MTKM Access application.

What it proves
--------------
Without Microsoft Access or the ACE OLE DB provider installed, this script still
executes the project's real artefacts:

  * database/schema/001_CreateTables.sql       - all 16 tables
  * database/indexes/001_CreateIndexes.sql     - every unique and search index
  * database/relationships/relationships.psd1  - every DAO relation, enforced
  * database/seeds/*.psd1                      - every demonstration row
  * database/queries/*.sql                     - all saved QueryDefs

It does so against SQLite, translating the Access dialect on the way in
(tests/preflight/access_sql.py).

What it does not prove
----------------------
Anything that requires the ACE engine itself: VBA compilation, form and report
objects, the Access UI, DAO relation attributes applied through the object model,
and field-level validation rules (database/schema/002_ColumnProperties.psd1).
Those still need a machine with Access. This is a pre-flight, not a substitute
for Build-All.

Exit code is 0 only when every check passes, so it can gate a build.

Usage
-----
    python tests/preflight/run_preflight.py
    python tests/preflight/run_preflight.py --database build/preflight/preflight.db
"""

from __future__ import annotations

import argparse
import json
import pathlib
import sqlite3
import sys

import access_sql
import query_catalog
import schema_builder
import seed_loader

REPO_ROOT = pathlib.Path(__file__).resolve().parents[2]

SCHEMA_FILE = REPO_ROOT / "database" / "schema" / "001_CreateTables.sql"
INDEX_FILE = REPO_ROOT / "database" / "indexes" / "001_CreateIndexes.sql"
MANIFEST_FILE = REPO_ROOT / "database" / "queries" / "queries.json"
QUERY_DIRECTORY = REPO_ROOT / "database" / "queries"
SEED_FILE = REPO_ROOT / "build" / "preflight" / "seeds.json"

# The schema contract: 16 tables, and the identity column of each.
EXPECTED_TABLES = {
    "tblCategories",
    "tblTechnicians",
    "tblDevices",
    "tblDocuments",
    "tblDocumentVersions",
    "tblProcedures",
    "tblProcedureVersions",
    "tblProcedureSteps",
    "tblProcedureDevices",
    "tblReferenceCases",
    "tblCaseProcedures",
    "tblImportHistory",
    "tblImportErrors",
    "tblAuditLog",
    "tblSettings",
    "tblImportStaging",
}

# Query shapes the dashboard depends on. A dashboard tile reading the wrong
# number of rows or the wrong number of columns is a silent UI defect.
EXPECTED_ROW_COUNT = {
    "qryDashboardCounters": 1,
    "qryDashboardStatusDistribution": 4,
}

EXPECTED_COLUMN_COUNT = {
    "qryDashboardCounters": 9,
}


class Report:
    """Collects pass/fail results and prints them in sections."""

    def __init__(self):
        self.failures = 0
        self.checks = 0

    def section(self, title: str) -> None:
        print()
        print("=== {0}".format(title))

    def pass_(self, message: str) -> None:
        self.checks += 1
        print("  PASS  {0}".format(message))

    def fail(self, message: str) -> None:
        self.checks += 1
        self.failures += 1
        print("  FAIL  {0}".format(message))

    def check(self, condition: bool, message: str, detail: str = "") -> bool:
        if condition:
            self.pass_(message)
            return True
        self.fail(message if not detail else "{0} -- {1}".format(message, detail))
        return False


def _read(path: pathlib.Path) -> str:
    if not path.is_file():
        raise SystemExit("required file is missing: {0}".format(path))
    return path.read_text(encoding="utf-8")


def _count(connection, table: str) -> int:
    return connection.execute("SELECT COUNT(*) FROM {0}".format(table)).fetchone()[0]


def build_database(connection, report: Report) -> dict:
    """Create the tables and indexes; return table name to column list."""
    ddl_sql = _read(SCHEMA_FILE)
    index_sql = _read(INDEX_FILE)

    payload = json.loads(_read(SEED_FILE))
    relations = payload.get("relations") or []
    if not relations:
        raise SystemExit(
            "the exported seed payload carries no relations; re-run "
            "tests\\preflight\\Export-SeedJson.ps1"
        )

    connection.execute("PRAGMA foreign_keys = ON")

    report.section("Schema")
    translated = schema_builder.translate_tables(ddl_sql)
    tables = {}
    structure_ok = True

    for table, sql in translated:
        try:
            with_fk, applied = schema_builder.inject_foreign_keys(sql, table, relations)
            connection.execute(with_fk)
            tables[table] = schema_builder.column_names(sql)
        except (sqlite3.Error, schema_builder.SchemaError) as error:
            structure_ok = False
            report.fail("{0}: {1}".format(table, error))

    if structure_ok:
        report.pass_("{0} tables created".format(len(tables)))

    missing = EXPECTED_TABLES - set(tables)
    extra = set(tables) - EXPECTED_TABLES
    report.check(
        not missing and not extra,
        "the table set matches the 16-table contract",
        _describe_set_difference(missing, extra),
    )

    indexes = schema_builder.translate_indexes(index_sql)
    index_ok = True
    for sql in indexes:
        try:
            connection.execute(sql)
        except sqlite3.Error as error:
            index_ok = False
            report.fail("{0}: {1}".format(_index_name(sql), error))
    if index_ok:
        report.pass_("{0} indexes created (unique constraints included)".format(len(indexes)))

    return tables


def check_relations(connection, tables: dict, relations: list, report: Report) -> None:
    """Confirm every relation names tables and columns that exist."""
    report.section("Relations")
    problems = []
    for relation in relations:
        name = relation.get("Name")
        table = relation.get("Table")
        foreign_table = relation.get("ForeignTable")
        fields = relation.get("Fields") or []

        if table not in tables:
            problems.append("{0}: unknown table {1}".format(name, table))
            continue
        if foreign_table not in tables:
            problems.append("{0}: unknown foreign table {1}".format(name, foreign_table))
            continue
        if not fields:
            problems.append("{0}: declares no fields".format(name))
            continue

        for mapping in fields:
            column = mapping.get("Name")
            foreign_column = mapping.get("ForeignName")
            if column not in tables[table]:
                problems.append("{0}: {1} has no column {2}".format(name, table, column))
            if foreign_column not in tables[foreign_table]:
                problems.append(
                    "{0}: {1} has no column {2}".format(name, foreign_table, foreign_column)
                )

    if problems:
        for problem in problems:
            report.fail(problem)
        return

    report.pass_("{0} relations reference real tables and columns".format(len(relations)))
    report.pass_("relations are enforced as SQLite foreign keys (PRAGMA foreign_keys = ON)")


def load_seed(connection, report: Report) -> dict:
    """Load the demonstration data and confirm the row volumes."""
    report.section("Seed data")
    payload = json.loads(_read(SEED_FILE))

    loader = seed_loader.SeedLoader(connection, payload)
    try:
        counts = loader.load()
    except (seed_loader.SeedError, sqlite3.Error) as error:
        report.fail("seed load failed: {0}".format(error))
        return {}

    for table in sorted(counts):
        report.pass_("{0:<24} {1:>4} rows".format(table, counts[table]))

    reference = payload["reference"]
    expectations = {
        "tblCategories": len(reference["Categories"]),
        "tblTechnicians": len(reference["Technicians"]),
        "tblDevices": len(reference["Devices"]),
        "tblSettings": len(reference["Settings"]),
        "tblDocuments": len(payload["documents"]["Documents"]),
        "tblProcedures": len(payload["procedures"]["Procedures"]),
        "tblReferenceCases": len(payload["cases"]["Cases"]),
        "tblCaseProcedures": len(payload["cases"]["Associations"]),
    }
    mismatches = []
    for table, expected in expectations.items():
        actual = _count(connection, table)
        if actual != expected:
            mismatches.append("{0} holds {1}, seed declares {2}".format(table, actual, expected))

    report.check(
        not mismatches,
        "row volumes match what the seed files declare",
        "; ".join(mismatches),
    )
    return counts


def check_integrity(connection, report: Report) -> None:
    """Foreign keys, uniqueness and the invariants the application relies on."""
    report.section("Integrity")

    violations = connection.execute("PRAGMA foreign_key_check").fetchall()
    report.check(
        not violations,
        "no foreign key violations",
        "{0} violation(s), first: {1}".format(len(violations), violations[0]) if violations else "",
    )

    problematic = connection.execute(
        "SELECT DocumentID, COUNT(*) FROM tblDocumentVersions "
        "WHERE IsCurrentPublished = 1 GROUP BY DocumentID HAVING COUNT(*) > 1"
    ).fetchall()
    report.check(
        not problematic,
        "BR-10: at most one published version per document",
        "documents with several: {0}".format(problematic),
    )

    undated = connection.execute(
        "SELECT COUNT(*) FROM tblDocuments "
        "WHERE CreatedAt IS NULL OR CreatedAt = ''"
    ).fetchone()[0]
    report.check(undated == 0, "every document has a creation date")

    versionless = connection.execute(
        "SELECT COUNT(*) FROM tblDocuments d "
        "WHERE NOT EXISTS (SELECT 1 FROM tblDocumentVersions v WHERE v.DocumentID = d.DocumentID)"
    ).fetchone()[0]
    report.check(versionless == 0, "every document has at least one version")

    sparse = connection.execute(
        "SELECT ProcedureVersionID FROM tblProcedureSteps "
        "GROUP BY ProcedureVersionID "
        "HAVING MIN(StepNumber) <> 1 OR MAX(StepNumber) <> COUNT(*)"
    ).fetchall()
    report.check(
        not sparse,
        "BR-14: step numbers are dense and start at 1",
        "procedure versions with gaps: {0}".format(sparse),
    )

    unbalanced = connection.execute(
        "SELECT ImportID FROM tblImportHistory "
        "WHERE TotalRows <> InsertedRows + UpdatedRows + SkippedRows + RejectedRows"
    ).fetchall()
    report.check(
        not unbalanced,
        "import buckets sum to the total row count",
        "import runs off balance: {0}".format(unbalanced),
    )

    orphan_procedures = connection.execute(
        "SELECT COUNT(*) FROM tblProcedures p "
        "WHERE NOT EXISTS ("
        "  SELECT 1 FROM tblProcedureVersions pv WHERE pv.ProcedureID = p.ProcedureID)"
    ).fetchone()[0]
    report.check(orphan_procedures == 0, "every procedure owns structured content")


def run_queries(connection, report: Report) -> dict:
    """Execute every saved QueryDef and hold it to its declared result shape."""
    report.section("Queries")

    manifest = query_catalog.load_manifest(MANIFEST_FILE)
    entries = query_catalog.extract_queries(manifest, QUERY_DIRECTORY)
    report.pass_("{0} QueryDefs extracted from {1} file(s)".format(
        len(entries), len({entry['file'] for entry in entries})))

    dashboard = {}
    failures = 0

    for entry in entries:
        name = entry["name"]
        neutral = query_catalog.neutral_parameters(entry)
        parameter_names = {str(p.get("name")): str(p.get("name")) for p in entry["parameters"]}

        try:
            translation = access_sql.translate_query(entry["sql"], parameter_names)
        except access_sql.TranslationError as error:
            report.fail("{0}: translation failed: {1}".format(name, error))
            failures += 1
            continue

        if translation.unsupported:
            report.fail(
                "{0}: uses Access-only construct(s) {1}".format(
                    name, ", ".join(translation.unsupported)
                )
            )
            failures += 1
            continue

        missing = [p for p in translation.parameters if p not in neutral]
        if missing:
            report.fail(
                "{0}: binds undeclared parameter(s) {1}".format(name, ", ".join(missing))
            )
            failures += 1
            continue

        bindings = {p: neutral[p] for p in translation.parameters}
        try:
            if bindings:
                rows = connection.execute(translation.sql, bindings).fetchall()
            else:
                rows = connection.execute(translation.sql).fetchall()
        except sqlite3.Error as error:
            report.fail("{0}: {1}".format(name, error))
            print("        SQL: {0}".format(_collapse(translation.sql)))
            failures += 1
            continue

        detail = "{0} row(s)".format(len(rows))
        if rows:
            detail += ", {0} column(s)".format(len(rows[0]))

        expected_rows = EXPECTED_ROW_COUNT.get(name)
        expected_columns = EXPECTED_COLUMN_COUNT.get(name)

        if expected_rows is not None and len(rows) != expected_rows:
            report.fail(
                "{0}: {1}; the dashboard expects {2} row(s)".format(name, detail, expected_rows)
            )
            failures += 1
            continue
        if expected_columns is not None and rows and len(rows[0]) != expected_columns:
            report.fail(
                "{0}: {1}; the dashboard binds {2} column(s)".format(
                    name, detail, expected_columns
                )
            )
            failures += 1
            continue

        report.pass_("{0:<46} {1}".format(name, detail))
        if name in EXPECTED_ROW_COUNT:
            dashboard[name] = rows

    report.check(
        failures == 0,
        "all {0} saved queries execute".format(len(entries)),
        "{0} failed".format(failures),
    )
    return dashboard


def show_dashboard(dashboard: dict, report: Report) -> None:
    """Print the KPI values so the numbers are visible, not just "it ran"."""
    counters = dashboard.get("qryDashboardCounters")
    if not counters:
        return

    report.section("Dashboard counters as loaded")
    row = counters[0]
    labels = [
        "TotalDocuments",
        "PublishedDocuments",
        "DraftDocuments",
        "PendingReviewDocuments",
        "ApprovedProcedures",
        "ReferenceCases",
        "LinkedCases",
        "LastImportAt",
        "UpcomingReviews",
    ]
    for index, label in enumerate(labels):
        if index >= len(row):
            break
        print("  {0:<24} {1}".format(label, row[index]))

    distribution = dashboard.get("qryDashboardStatusDistribution")
    if distribution:
        report.section("Version status distribution")
        for status, count in distribution:
            print("  {0:<24} {1}".format(status, count))


def _describe_set_difference(missing: set, extra: set) -> str:
    parts = []
    if missing:
        parts.append("missing: {0}".format(", ".join(sorted(missing))))
    if extra:
        parts.append("unexpected: {0}".format(", ".join(sorted(extra))))
    return "; ".join(parts)


def _index_name(sql: str) -> str:
    tokens = sql.split()
    for index, token in enumerate(tokens):
        if token.upper() == "INDEX" and index + 1 < len(tokens):
            return tokens[index + 1]
    return _collapse(sql)


def _collapse(text: str, limit: int = 200) -> str:
    collapsed = " ".join(text.split())
    if len(collapsed) <= limit:
        return collapsed
    return collapsed[:limit] + "..."


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument(
        "--database",
        default=":memory:",
        help="SQLite file to build (default: in memory)",
    )
    arguments = parser.parse_args(argv)

    print("MTKM pre-flight (Access-free)")
    print("  repository: {0}".format(REPO_ROOT))

    connection = sqlite3.connect(arguments.database)
    report = Report()

    try:
        tables = build_database(connection, report)
        payload = json.loads(_read(SEED_FILE))
        check_relations(connection, tables, payload.get("relations") or [], report)
        load_seed(connection, report)
        check_integrity(connection, report)
        dashboard = run_queries(connection, report)
        show_dashboard(dashboard, report)
    finally:
        connection.close()

    report.section("Summary")
    print("  checks run : {0}".format(report.checks))
    print("  failures   : {0}".format(report.failures))

    if report.failures:
        print()
        print("PRE-FLIGHT FAILED")
        return 1

    print()
    print("PRE-FLIGHT PASSED")
    print("  Reminder: VBA, forms, reports and field validation rules still")
    print("  require a machine with Microsoft Access for a full Build-All.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
