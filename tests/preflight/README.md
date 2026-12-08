# Pre-flight (Access-free)

Runs the project's real SQL artefacts against SQLite so the schema, the
relations, the seed data and the saved queries are proven to work **before** a
machine with Microsoft Access is involved.

This exists because the first time any of that SQL used to run was during
`Build-All.ps1` on a machine with Access installed. A mistake in a query or a
relation then surfaced late, as a build failure, on whichever machine happened to
have the engine.

## Running it

```powershell
.\scripts\Test-Preflight.ps1
```

or directly:

```powershell
python tests\preflight\run_preflight.py
```

Exit code is `0` only when every check passes, so it can gate a build.

To keep the database for inspection:

```powershell
python tests\preflight\run_preflight.py --database build\preflight\preflight.db
```

## What it checks

| Area | Check |
| --- | --- |
| Schema | All 16 `CREATE TABLE` statements execute; the table set matches the contract |
| Indexes | All 36 `CREATE INDEX` / `CREATE UNIQUE INDEX` statements execute |
| Relations | Every one of the 17 DAO relations names real tables and columns, and is enforced as a SQLite foreign key |
| Seed data | Every demonstration row loads, and row volumes match what the seed files declare |
| Integrity | No foreign key violations; one published version per document (BR-10); dense step numbers (BR-14); balanced import buckets |
| Queries | All 67 saved QueryDefs execute with their neutral parameter bindings, and the dashboard queries return the row and column counts the form binds |

The dashboard counters are also printed, so the values behind the tiles are
visible rather than merely "the query ran".

## What it does not check

Anything that needs the ACE engine:

* VBA compilation and the modules in `src/modules`
* forms and reports, and their code-behind
* DAO relation attributes as applied through the object model
* field-level validation rules and defaults from
  `database/schema/002_ColumnProperties.psd1`
* the Access UI itself

Those still require a full `scripts\Build-All.ps1` on a machine with Microsoft
Access, or with the Microsoft Access Database Engine 2016 Redistributable
(`winget install Microsoft.AccessDatabaseEngine2016`, elevated).

## How it works

The SQL is **not** re-authored for SQLite. The files that ship are the files that
run:

```
database/schema/001_CreateTables.sql        -> access_sql.translate_ddl
database/indexes/001_CreateIndexes.sql      -> access_sql.translate_index
database/relationships/relationships.psd1   -> injected as FOREIGN KEY clauses
database/queries/*.sql                      -> access_sql.translate_query
database/seeds/*.psd1                       -> seed_loader.py
```

The Access dialect is translated on the way in: `IIf`, `Nz`, `Date()`, `Now()`,
`DateValue()`, `DateDiff()`, `&` concatenation, `True`/`False`, `#date#`
literals, double-quoted strings, `PARAMETERS` headers, bracketed parameter names,
`SELECT TOP n`, and Access `*`/`?` wildcards.

`access_sql.py` refuses to guess. A construct it does not recognise is reported
as a failure and names the query, rather than being silently approximated into a
query with different semantics.

## Faithfulness notes

* **Seed parsing is not reimplemented.** `Export-SeedJson.ps1` reads the `.psd1`
  files with `Import-PowerShellDataFile` - the same call `Seed-Database.ps1`
  uses - and hands the result over as JSON.
* **Query splitting is not reimplemented either.** `query_catalog.split_sections`
  reproduces `Get-MtkmQuerySections` from `Build-Queries.ps1`, including the
  `-- @@QUERY` marker and the single-query fallback.
* **The seed loader is duplicated, deliberately.** `seed_loader.py` mirrors the
  column mapping in `Seed-Database.ps1` because that script is bound to a DAO
  `Database` object. If the mapping in `Seed-Database.ps1` changes, this loader
  has to change with it.
* **Booleans.** Access stores Yes/No as -1/0; SQLite here stores 1/0. Queries
  comparing against `True`/`False` are rewritten to the numeric form used here,
  and the integrity checks assert on the resulting values, so the meaning is
  preserved even though the encoding differs.

## Files

| File | Responsibility |
| --- | --- |
| `Export-SeedJson.ps1` | Parses the seed and relation `.psd1` files into `build\preflight\seeds.json` |
| `access_sql.py` | Access to SQLite dialect translation, including the DDL |
| `schema_builder.py` | Turns the DDL and indexes into executable SQLite, injecting relations |
| `seed_loader.py` | Loads the demonstration data, mirroring `Seed-Database.ps1` |
| `query_catalog.py` | Reads `queries.json` and extracts each QueryDef's SQL |
| `run_preflight.py` | Orchestrates the checks and reports pass/fail |
