<#
    Momentum Technical Knowledge Manager (MTKM)
    relationships.psd1 - declarative DAO relation definitions.

    Access SQL cannot express FOREIGN KEY constraints, so referential integrity
    is created through DAO Relation objects by scripts/Build-Relationships.ps1.

    Each entry maps to:

        Dim rel As DAO.Relation
        Set rel = db.CreateRelation(Name, Table, ForeignTable, Attributes)
        rel.Fields.Append rel.CreateField(Field)     ' with .ForeignName = ForeignName
        db.Relations.Append rel

    Attributes
    ----------
    0                  referential integrity enforced, NO cascade of any kind.
                       This is the default for every relation in this file.
    2                  dbRelationDontEnforce  (used only where noted)
    256                dbRelationUpdateCascade
    4096               dbRelationDeleteCascade

    POLICY: no relation in this schema uses cascading delete or cascading
    update. Historical information is logically archived (IsArchived / IsActive /
    VersionStatus = 'Archived'); a physical delete that would orphan history is
    refused by the engine. Deliberate rule, recorded as BR-33.

    Nullable foreign keys
    ---------------------
    A relation is still enforced when the foreign key column allows Null:
    Access permits an unset (Null) value and validates every non-Null value.
    Columns such as tblDocumentVersions.ReviewedByID use this.
#>
@{
    Relations = @(

        # ---------------------------------------------------------------- core
        @{
            Name         = 'relDocumentsCategory'
            Table        = 'tblDocuments'
            ForeignTable = 'tblCategories'
            Attributes   = 0
            Fields       = @(@{ Name = 'CategoryID'; ForeignName = 'CategoryID' })
            Comment      = 'A document must belong to an existing category.'
        }

        @{
            Name         = 'relDocumentsAuthor'
            Table        = 'tblDocuments'
            ForeignTable = 'tblTechnicians'
            Attributes   = 0
            Fields       = @(@{ Name = 'AuthorID'; ForeignName = 'TechnicianID' })
            Comment      = 'A document must have a registered author. Technicians are reference records, not logins.'
        }

        # ------------------------------------------------------------ versions
        @{
            Name         = 'relVersionsDocument'
            Table        = 'tblDocumentVersions'
            ForeignTable = 'tblDocuments'
            Attributes   = 0
            Fields       = @(@{ Name = 'DocumentID'; ForeignName = 'DocumentID' })
            Comment      = 'Versions belong to a document identity; deleting a document is refused while versions exist.'
        }

        @{
            Name         = 'relVersionsCreatedBy'
            Table        = 'tblDocumentVersions'
            ForeignTable = 'tblTechnicians'
            Attributes   = 0
            Fields       = @(@{ Name = 'CreatedByID'; ForeignName = 'TechnicianID' })
            Comment      = 'Nullable: historical versions may have an unknown creator.'
        }

        @{
            Name         = 'relVersionsReviewedBy'
            Table        = 'tblDocumentVersions'
            ForeignTable = 'tblTechnicians'
            Attributes   = 0
            Fields       = @(@{ Name = 'ReviewedByID'; ForeignName = 'TechnicianID' })
            Comment      = 'Nullable: unset until a reviewer is assigned (BR-09).'
        }

        # ---------------------------------------------------------- procedures
        @{
            Name         = 'relProceduresDocument'
            Table        = 'tblProcedures'
            ForeignTable = 'tblDocuments'
            Attributes   = 0
            Fields       = @(@{ Name = 'DocumentID'; ForeignName = 'DocumentID' })
            Comment      = 'One-to-one: a procedure is the structured form of a document.'
        }

        @{
            Name         = 'relProcedureVersionsProcedure'
            Table        = 'tblProcedureVersions'
            ForeignTable = 'tblProcedures'
            Attributes   = 0
            Fields       = @(@{ Name = 'ProcedureID'; ForeignName = 'ProcedureID' })
            Comment      = 'Structured SOP content belongs to a procedure.'
        }

        @{
            Name         = 'relProcedureVersionsVersion'
            Table        = 'tblProcedureVersions'
            ForeignTable = 'tblDocumentVersions'
            Attributes   = 0
            Fields       = @(@{ Name = 'VersionID'; ForeignName = 'VersionID' })
            Comment      = 'THE structural guarantee: a procedure version is anchored to one document version, which itself belongs to one document.'
        }

        @{
            Name         = 'relStepsProcedureVersion'
            Table        = 'tblProcedureSteps'
            ForeignTable = 'tblProcedureVersions'
            Attributes   = 0
            Fields       = @(@{ Name = 'ProcedureVersionID'; ForeignName = 'ProcedureVersionID' })
            Comment      = 'Ordered steps hang off the version, so historical step lists survive revisioning.'
        }

        @{
            Name         = 'relProcedureDevicesProcedureVersion'
            Table        = 'tblProcedureDevices'
            ForeignTable = 'tblProcedureVersions'
            Attributes   = 0
            Fields       = @(@{ Name = 'ProcedureVersionID'; ForeignName = 'ProcedureVersionID' })
            Comment      = 'Device coverage is version-scoped so it is preserved historically.'
        }

        @{
            Name         = 'relProcedureDevicesDevice'
            Table        = 'tblProcedureDevices'
            ForeignTable = 'tblDevices'
            Attributes   = 0
            Fields       = @(@{ Name = 'DeviceID'; ForeignName = 'DeviceID' })
            Comment      = 'Many-to-many between procedure versions and device models.'
        }

        # ------------------------------------------------------ reference cases
        @{
            Name         = 'relReferenceCasesCategory'
            Table        = 'tblReferenceCases'
            ForeignTable = 'tblCategories'
            Attributes   = 0
            Fields       = @(@{ Name = 'CategoryID'; ForeignName = 'CategoryID' })
            Comment      = 'Nullable: an unmapped Salesforce category leaves the case unclassified.'
        }

        @{
            Name         = 'relCaseProceduresCase'
            Table        = 'tblCaseProcedures'
            ForeignTable = 'tblReferenceCases'
            Attributes   = 0
            Fields       = @(@{ Name = 'ReferenceCaseID'; ForeignName = 'ReferenceCaseID' })
            Comment      = 'Association survives every subsequent import of the case (BR-30).'
        }

        @{
            Name         = 'relCaseProceduresProcedureVersion'
            Table        = 'tblCaseProcedures'
            ForeignTable = 'tblProcedureVersions'
            Attributes   = 0
            Fields       = @(@{ Name = 'ProcedureVersionID'; ForeignName = 'ProcedureVersionID' })
            Comment      = 'A case is linked to the exact revision that resolved it, never to a moving target.'
        }

        @{
            Name         = 'relCaseProceduresLinkedBy'
            Table        = 'tblCaseProcedures'
            ForeignTable = 'tblTechnicians'
            Attributes   = 0
            Fields       = @(@{ Name = 'LinkedByID'; ForeignName = 'TechnicianID' })
            Comment      = 'Nullable: which technician recorded the association.'
        }

        # -------------------------------------------------------------- imports
        @{
            Name         = 'relImportErrorsImport'
            Table        = 'tblImportErrors'
            ForeignTable = 'tblImportHistory'
            Attributes   = 0
            Fields       = @(@{ Name = 'ImportID'; ForeignName = 'ImportID' })
            Comment      = 'Every rejection is attributable to the import run that produced it.'
        }

        @{
            Name         = 'relImportStagingImport'
            Table        = 'tblImportStaging'
            ForeignTable = 'tblImportHistory'
            Attributes   = 0
            Fields       = @(@{ Name = 'ImportID'; ForeignName = 'ImportID' })
            Comment      = 'Staged rows belong to exactly one import run.'
        }
    )

    # Relations deliberately NOT declared, with the reason recorded so a reviewer
    # does not mistake the omission for an oversight.
    NotDeclared = @(
        @{
            Candidate = 'tblAuditLog -> any entity'
            Reason    = 'The audit log intentionally has no foreign key: an entry must survive the logical archiving of the entity it describes, and must be able to reference entity kinds that own no table (Settings, Import).'
        }
        @{
            Candidate = 'tblImportErrors -> tblImportStaging'
            Reason    = 'An error can be raised before its staging row is committed, so a link would falsely require every rejected row to have staged successfully.'
        }
    )
}
