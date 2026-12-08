"""Load the MTKM demonstration data into the SQLite pre-flight database.

This mirrors scripts/Seed-Database.ps1 column for column. The mapping is
duplicated on purpose: the pre-flight has to run without a DAO session, and the
alternative - teaching the production seeder to talk to SQLite - would put test
scaffolding on the application's build path.

Duplication is only safe while it stays faithful, so every field name used here
is taken from the loader in Seed-Database.ps1 and every collection name from the
seed files themselves. Where the production script derives a value (the document
creation date is the earliest version date, a procedure is active only when the
underlying document is approved) the derivation is repeated, not simplified.
"""

from __future__ import annotations

import datetime

__all__ = ["SeedError", "SeedLoader"]


class SeedError(Exception):
    """Raised when the seed content does not match the schema."""


def _require(record: dict, key: str, context: str):
    """Fetch a mandatory field with an error that names the offending record."""
    if key not in record:
        raise SeedError("{0} is missing the field '{1}'".format(context, key))
    return record[key]


def _flag(value) -> int:
    """Access stores a Yes/No as a number; this pre-flight uses 1 and 0."""
    return 1 if value else 0


class SeedLoader:
    """Loads the seed collections into an open SQLite connection."""

    def __init__(self, connection, payload: dict):
        self._connection = connection
        self._payload = payload
        self._build_date = datetime.date.fromisoformat(payload["buildDate"])
        self._categories = {}
        self._technicians = {}
        self._devices = {}
        self._documents = {}
        self._versions = {}
        self._procedures = {}
        self.counts = {}

    # ------------------------------------------------------------------ public

    def load(self) -> dict:
        """Load every collection in foreign-key order and return row counts."""
        self._load_categories()
        self._load_technicians()
        self._load_devices()
        self._load_settings()
        self._load_documents()
        self._load_procedures()
        self._load_cases()
        self._record_import()
        return self.counts

    # ----------------------------------------------------------------- helpers

    def _insert(self, table: str, values: dict) -> int:
        columns = list(values.keys())
        placeholders = ", ".join(["?"] * len(columns))
        sql = "INSERT INTO {0} ({1}) VALUES ({2})".format(
            table, ", ".join(columns), placeholders
        )
        cursor = self._connection.execute(sql, [values[column] for column in columns])
        return cursor.lastrowid

    def _date(self, offset_days) -> str:
        """A required date, expressed as the day offset from the build date."""
        moment = self._build_date + datetime.timedelta(days=int(offset_days))
        return moment.strftime("%Y-%m-%d")

    def _optional_date(self, offset_days):
        """An optional date. The seed convention is that 0 means 'not set'."""
        if int(offset_days) == 0:
            return None
        return self._date(offset_days)

    # --------------------------------------------------------------- reference

    def _load_categories(self) -> None:
        count = 0
        for category in self._payload["reference"]["Categories"]:
            code = str(_require(category, "Code", "a category"))
            category_id = self._insert(
                "tblCategories",
                {
                    "CategoryCode": code,
                    "CategoryName": str(_require(category, "Name", "category " + code)),
                    "CategoryDescription": str(category.get("Description", "")),
                    "IsActive": 1,
                    "CreatedAt": self._date(0),
                    "UpdatedAt": None,
                },
            )
            self._categories[code] = category_id
            count += 1
        self.counts["tblCategories"] = count

    def _load_technicians(self) -> None:
        count = 0
        for technician in self._payload["reference"]["Technicians"]:
            code = str(_require(technician, "Code", "a technician"))
            technician_id = self._insert(
                "tblTechnicians",
                {
                    "TechnicianCode": code,
                    "FullName": str(_require(technician, "FullName", "technician " + code)),
                    "EmailAddress": str(technician.get("Email", "")),
                    "DepartmentName": str(technician.get("Department", "")),
                    "JobTitle": str(technician.get("JobTitle", "")),
                    "IsActive": 1,
                    "CreatedAt": self._date(0),
                },
            )
            self._technicians[code] = technician_id
            count += 1
        self.counts["tblTechnicians"] = count

    def _load_devices(self) -> None:
        count = 0
        for device in self._payload["reference"]["Devices"]:
            manufacturer = str(_require(device, "Manufacturer", "a device"))
            model = str(_require(device, "ModelName", "device " + manufacturer))
            device_id = self._insert(
                "tblDevices",
                {
                    "Manufacturer": manufacturer,
                    "ModelName": model,
                    "DeviceType": str(_require(device, "DeviceType", "device " + model)),
                    "DeviceDescription": str(device.get("Description", "")),
                    "IsActive": 1,
                },
            )
            self._devices["{0}|{1}".format(manufacturer, model)] = device_id
            count += 1
        self.counts["tblDevices"] = count

    def _load_settings(self) -> None:
        count = 0
        for setting in self._payload["reference"]["Settings"]:
            key = str(_require(setting, "Key", "a setting"))
            self._insert(
                "tblSettings",
                {
                    "SettingKey": key,
                    "SettingValue": str(setting.get("Value", "")),
                    "SettingDescription": str(setting.get("Description", "")),
                    "UpdatedAt": self._date(0),
                },
            )
            count += 1
        self.counts["tblSettings"] = count

    # --------------------------------------------------------------- documents

    def _load_documents(self) -> None:
        document_count = 0
        version_count = 0

        for document in self._payload["documents"]["Documents"]:
            code = str(_require(document, "Code", "a document"))
            category_code = str(_require(document, "CategoryCode", "document " + code))
            author_code = str(_require(document, "AuthorCode", "document " + code))

            if category_code not in self._categories:
                raise SeedError(
                    "document {0} references unknown category {1}".format(code, category_code)
                )
            if author_code not in self._technicians:
                raise SeedError(
                    "document {0} references unknown author {1}".format(code, author_code)
                )

            versions = document.get("Versions") or []
            if not versions:
                raise SeedError("document {0} declares no versions".format(code))

            # The register orders by when the document first existed, which is
            # the earliest creation date among its versions.
            earliest = min(int(v.get("CreatedOffsetDays", 0)) for v in versions)

            document_id = self._insert(
                "tblDocuments",
                {
                    "DocumentCode": code,
                    "DocumentTitle": str(_require(document, "Title", "document " + code)),
                    "DocumentDescription": str(document.get("Description", "")),
                    "CategoryID": self._categories[category_code],
                    "DocumentType": str(_require(document, "DocumentType", "document " + code)),
                    "AuthorID": self._technicians[author_code],
                    "ReviewDueDate": self._optional_date(document.get("ReviewDueOffsetDays", 0)),
                    "Keywords": str(document.get("Keywords", "")),
                    "CreatedAt": self._date(earliest),
                    "UpdatedAt": None,
                    "IsArchived": _flag(document.get("IsArchived")),
                },
            )
            self._documents[code] = document_id
            document_count += 1

            for version in versions:
                version_id = self._insert(
                    "tblDocumentVersions",
                    self._version_values(document_id, code, version),
                )
                key = "{0}|{1}.{2}".format(code, int(version["Major"]), int(version["Minor"]))
                self._versions[key] = version_id
                version_count += 1

        self.counts["tblDocuments"] = document_count
        self.counts["tblDocumentVersions"] = version_count

    def _version_values(self, document_id: int, code: str, version: dict) -> dict:
        created_by_code = str(version.get("CreatedByCode", "")).strip()
        reviewed_by_code = str(version.get("ReviewedByCode", "")).strip()

        created_by = self._technicians.get(created_by_code) if created_by_code else None
        reviewed_by = None
        if reviewed_by_code and reviewed_by_code != "0":
            reviewed_by = self._technicians.get(reviewed_by_code)

        label = "version {0} {1}.{2}".format(code, version.get("Major"), version.get("Minor"))

        return {
            "DocumentID": document_id,
            "MajorVersion": int(_require(version, "Major", label)),
            "MinorVersion": int(_require(version, "Minor", label)),
            "VersionStatus": str(_require(version, "Status", label)),
            "VersionTitle": str(version.get("Title", "")),
            "VersionSummary": str(version.get("Summary", "")),
            "DocumentContent": str(version.get("Content", "")),
            "FileLocation": str(version.get("FileLocation", "")),
            "StorageType": str(_require(version, "StorageType", label)),
            "ChangeSummary": str(version.get("ChangeSummary", "")),
            "CreatedByID": created_by,
            "ReviewedByID": reviewed_by,
            "CreatedAt": self._date(version.get("CreatedOffsetDays", 0)),
            "ReviewedAt": self._optional_date(version.get("ReviewedOffsetDays", 0)),
            "ApprovedAt": self._optional_date(version.get("ApprovedOffsetDays", 0)),
            "IsCurrentPublished": _flag(version.get("IsCurrentPublished")),
        }

    # -------------------------------------------------------------- procedures

    def _load_procedures(self) -> None:
        published = self._published_version_keys()

        procedure_count = 0
        version_count = 0
        step_count = 0
        device_link_count = 0

        for procedure in self._payload["procedures"]["Procedures"]:
            code = str(_require(procedure, "Code", "a procedure"))
            document_code = str(_require(procedure, "DocumentCode", "procedure " + code))

            if document_code not in self._documents:
                raise SeedError(
                    "procedure {0} references unknown document {1}".format(code, document_code)
                )
            version_key = published.get(document_code)
            if version_key is None:
                raise SeedError(
                    "document {0} has no published version, so procedure {1} "
                    "cannot be anchored".format(document_code, code)
                )
            document_version_id = self._versions.get(version_key)
            if document_version_id is None:
                raise SeedError(
                    "published version {0} not found for procedure {1}".format(version_key, code)
                )

            procedure_id = self._insert(
                "tblProcedures",
                {
                    "DocumentID": self._documents[document_code],
                    "ProcedureCode": code,
                    "CreatedAt": self._date(0),
                    "IsActive": _flag(str(procedure.get("Status", "")) == "Approved"),
                },
            )
            self._procedures[code] = procedure_id
            procedure_count += 1

            procedure_version_id = self._insert(
                "tblProcedureVersions",
                {
                    "ProcedureID": procedure_id,
                    "VersionID": document_version_id,
                    "ProcedureObjective": str(procedure.get("Objective", "")),
                    "ProcedureScope": str(procedure.get("Scope", "")),
                    "Symptoms": str(procedure.get("Symptoms", "")),
                    "PossibleCauses": str(procedure.get("PossibleCauses", "")),
                    "Prerequisites": str(procedure.get("Prerequisites", "")),
                    "EscalationCriteria": str(procedure.get("Escalation", "")),
                    "ExpectedOutcome": str(procedure.get("Expected", "")),
                    "RequiredTools": str(procedure.get("RequiredTools", "")),
                    "EstimatedMinutes": int(procedure.get("EstimatedMinutes", 0)),
                },
            )
            version_count += 1

            for step in procedure.get("Steps") or []:
                self._insert(
                    "tblProcedureSteps",
                    {
                        "ProcedureVersionID": procedure_version_id,
                        "StepNumber": int(_require(step, "Number", "a step of " + code)),
                        "StepTitle": str(_require(step, "Title", "step of " + code)),
                        "StepInstructions": str(step.get("Instructions", "")),
                        "ExpectedResult": str(step.get("ExpectedResult", "")),
                        "IsMandatory": _flag(step.get("IsMandatory")),
                    },
                )
                step_count += 1

            for device_key in procedure.get("Devices") or []:
                device_id = self._devices.get(str(device_key))
                if device_id is None:
                    raise SeedError(
                        "procedure {0} references unknown device {1}".format(code, device_key)
                    )
                self._insert(
                    "tblProcedureDevices",
                    {"ProcedureVersionID": procedure_version_id, "DeviceID": device_id},
                )
                device_link_count += 1

        self.counts["tblProcedures"] = procedure_count
        self.counts["tblProcedureVersions"] = version_count
        self.counts["tblProcedureSteps"] = step_count
        self.counts["tblProcedureDevices"] = device_link_count

    def _published_version_keys(self) -> dict:
        """Map each document code to the version key flagged as published."""
        keys = {}
        for document in self._payload["documents"]["Documents"]:
            code = str(document["Code"])
            for version in document.get("Versions") or []:
                if version.get("IsCurrentPublished"):
                    keys[code] = "{0}|{1}.{2}".format(
                        code, int(version["Major"]), int(version["Minor"])
                    )
        return keys

    # ------------------------------------------------------------------- cases

    def _load_cases(self) -> None:
        case_ids = {}
        case_count = 0

        for case in self._payload["cases"]["Cases"]:
            case_number = str(_require(case, "CaseNumber", "a reference case"))
            opened_offset = int(case.get("OpenedOffsetDays", 0))
            closed_offset = int(case.get("ClosedOffsetDays", 0))

            reference_case_id = self._insert(
                "tblReferenceCases",
                {
                    "SalesforceID": str(_require(case, "SalesforceId", "case " + case_number)),
                    "CaseNumber": case_number,
                    "CaseSubject": str(_require(case, "Subject", "case " + case_number)),
                    "CaseDescription": str(case.get("Description", "")),
                    "CaseStatus": str(case.get("Status", "")),
                    "CasePriority": str(case.get("Priority", "")),
                    "CategoryID": None,
                    "CreatedDate": self._date(opened_offset),
                    "ClosedDate": None if closed_offset == 0 else self._date(closed_offset),
                    "SourceModifiedAt": self._date(opened_offset),
                    "ImportedAt": self._date(0),
                    "IsArchived": 0,
                },
            )
            case_ids[case_number] = reference_case_id
            case_count += 1

        association_count = 0
        procedure_version_by_code = self._procedure_versions_by_code()

        for association in self._payload["cases"]["Associations"]:
            case_number = str(_require(association, "CaseNumber", "an association"))
            procedure_code = str(_require(association, "ProcedureCode", "an association"))

            if case_number not in case_ids:
                raise SeedError("association references unknown case {0}".format(case_number))
            procedure_version_id = procedure_version_by_code.get(procedure_code)
            if procedure_version_id is None:
                raise SeedError(
                    "association references unknown procedure {0}".format(procedure_code)
                )

            self._insert(
                "tblCaseProcedures",
                {
                    "ReferenceCaseID": case_ids[case_number],
                    "ProcedureVersionID": procedure_version_id,
                    "AssociationNotes": str(association.get("Outcome", "")),
                    "LinkedAt": self._date(0),
                    "LinkedByID": None,
                },
            )
            association_count += 1

        self.counts["tblReferenceCases"] = case_count
        self.counts["tblCaseProcedures"] = association_count

    def _procedure_versions_by_code(self) -> dict:
        """Resolve a procedure code to the procedure version that carries it."""
        rows = self._connection.execute(
            "SELECT p.ProcedureCode, pv.ProcedureVersionID "
            "FROM tblProcedures p "
            "INNER JOIN tblProcedureVersions pv ON p.ProcedureID = pv.ProcedureID"
        ).fetchall()
        return {row[0]: row[1] for row in rows}

    # ------------------------------------------------------------------ import

    def _record_import(self) -> None:
        """Record the seed as an import run, as Seed-Database.ps1 does.

        Its provenance is then visible inside the application, not only in the
        build log.
        """
        documents = self.counts.get("tblDocuments", 0)
        versions = self.counts.get("tblDocumentVersions", 0)
        steps = self.counts.get("tblProcedureSteps", 0)
        cases = self.counts.get("tblReferenceCases", 0)
        total = documents + versions + steps + cases

        self._insert(
            "tblImportHistory",
            {
                "FileName": "database/seeds (synthetic demonstration data)",
                "StartedAt": self._date(0),
                "CompletedAt": self._date(0),
                "TotalRows": total,
                "InsertedRows": total,
                "UpdatedRows": 0,
                "SkippedRows": 0,
                "RejectedRows": 0,
                "ImportStatus": "Completed",
                "ImportNotes": (
                    "Seeded from the versioned seed files. "
                    "All content is synthetic and fictional."
                ),
            },
        )
