"""Read the MTKM query catalogue and the SQL behind each saved QueryDef.

The catalogue is database/queries/queries.json. It names each QueryDef, the file
that defines it, the module it belongs to and the parameters the VBA layer binds.

Two layouts exist, exactly as scripts/Build-Queries.ps1 describes:

  * multi-query files mark each section with a line holding only the marker
    followed by an identifier;
  * single-query files hold one query and predate the marker convention.

The extraction here reproduces Get-MtkmQuerySections from that script, so the
pre-flight executes the same SQL the builder would install. If the two ever
disagree the pre-flight would be checking a different catalogue than the one
shipped, which is precisely the mistake this module has to avoid.
"""

from __future__ import annotations

import json
import pathlib
import re

__all__ = [
    "CatalogError",
    "load_manifest",
    "split_sections",
    "extract_queries",
    "neutral_parameters",
]


class CatalogError(Exception):
    """Raised when the manifest and the SQL files disagree."""


# Neutral values supplied for a filter parameter to mean "do not filter".
# The manifest declares them; these are only the fallback when it does not.
_DEFAULTS_BY_TYPE = {
    "text": "",
    "long": 0,
    "boolean": 0,
    "datetime": "1900-01-01",
}


def load_manifest(path) -> dict:
    """Read the query manifest."""
    with pathlib.Path(path).open(encoding="utf-8") as handle:
        manifest = json.load(handle)
    if not isinstance(manifest.get("queries"), list):
        raise CatalogError("the manifest does not declare a 'queries' array")
    return manifest


def split_sections(content: str, fallback_name: str, marker: str) -> dict:
    """Split a query file into ordered name to SQL sections.

    Text before the first marker is file commentary and is discarded. A file
    with no marker at all is returned whole under ``fallback_name``.
    """
    pattern = re.compile(
        r"^\s*" + re.escape(marker) + r"\s+([A-Za-z_][A-Za-z0-9_]*)\s*$",
        re.IGNORECASE,
    )

    sections = {}
    current_name = None
    buffer = []
    saw_marker = False

    for line in content.splitlines():
        match = pattern.match(line)
        if match:
            if saw_marker and current_name:
                sections[current_name] = "\n".join(buffer).strip()
            buffer = []
            current_name = match.group(1)
            saw_marker = True
            continue
        if saw_marker:
            buffer.append(line)

    if saw_marker:
        if current_name:
            sections[current_name] = "\n".join(buffer).strip()
    else:
        sections[fallback_name] = content.strip()

    return sections


def extract_queries(manifest: dict, query_directory) -> list:
    """Return one record per declared QueryDef, with its SQL attached."""
    directory = pathlib.Path(query_directory)
    marker = str(manifest.get("marker") or "-- @@QUERY")

    by_file = {}
    order = []
    for entry in manifest["queries"]:
        file_name = str(entry["file"])
        if file_name not in by_file:
            by_file[file_name] = []
            order.append(file_name)
        by_file[file_name].append(entry)

    resolved = []
    problems = []

    for file_name in order:
        entries = by_file[file_name]
        path = directory / file_name
        if not path.is_file():
            problems.append("query file not found: {0}".format(file_name))
            continue

        content = path.read_text(encoding="utf-8")
        sections = split_sections(content, str(entries[0]["name"]), marker)

        for entry in entries:
            name = str(entry["name"])
            sql = sections.get(name)
            if sql is None:
                problems.append(
                    "{0}: no SQL found in {1}; the marker is missing and the "
                    "file is not single-query".format(name, file_name)
                )
                continue
            if not sql.strip():
                problems.append("{0}: the section in {1} is empty".format(name, file_name))
                continue
            resolved.append(
                {
                    "name": name,
                    "file": file_name,
                    "module": str(entry.get("module", "")),
                    "kind": str(entry.get("kind", "")),
                    "purpose": str(entry.get("purpose", "")),
                    "parameters": entry.get("parameters") or [],
                    "sql": sql,
                }
            )

        declared = {str(entry["name"]) for entry in entries}
        for section_name in sections:
            if section_name not in declared:
                problems.append(
                    "{0}: marked in {1} but absent from the manifest".format(
                        section_name, file_name
                    )
                )

    if problems:
        raise CatalogError("; ".join(problems))

    return resolved


def neutral_parameters(entry: dict) -> dict:
    """Return the neutral binding for each parameter a query declares.

    A neutral value disables the filter it drives, which is why the register
    queries are exercised against the whole repository rather than against an
    empty result set.
    """
    values = {}
    for parameter in entry.get("parameters") or []:
        name = str(parameter.get("name"))
        declared_type = str(parameter.get("type", "Text")).strip().lower()
        neutral = parameter.get("neutral")

        if declared_type == "boolean":
            values[name] = 1 if neutral else 0
        elif declared_type == "long":
            values[name] = int(neutral) if neutral not in (None, "") else 0
        else:
            if neutral is None:
                neutral = _DEFAULTS_BY_TYPE.get(declared_type, "")
            values[name] = str(neutral)
    return values
