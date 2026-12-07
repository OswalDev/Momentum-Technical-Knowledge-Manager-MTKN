<#
    Momentum Technical Knowledge Manager (MTKM)
    002_ColumnProperties.psd1 - DAO field properties that Access DDL cannot carry.

    Access SQL CREATE TABLE accepts neither DEFAULT nor VALIDATION RULE, so these
    are applied afterwards by scripts/Build-Tables.ps1:

        Set fld = tdef.Fields(name)
        fld.DefaultValue      = entry.Default
        fld.ValidationRule    = entry.Rule
        fld.ValidationText    = entry.Text
        fld.Description       = entry.Description
        fld.AllowZeroLength   = entry.AllowZeroLength

    Order matters: AllowZeroLength must be set before the property is appended,
    and ValidationRule/ValidationText must be created through CreateProperty when
    Access reports them as not-yet-existing. Build-Tables.ps1 handles both cases.

    Rule syntax notes
    -----------------
    * Text vocabularies use  In("a","b","c")  - the only list form Access accepts.
    * Booleans are stored as -1 (True) / 0 (False); DefaultValue uses the words
      True and False, which Access normalises on save.
    * Date rules compare against the Date() function at the moment of the write.
    * Rules are deliberately permissive where a column is optional: every
      optional column starts its rule with  Is Null Or ...  otherwise a blank
      value would be rejected.
#>
@{
    Tables = @{

        # ====================================================================
        # tblCategories - technical domain taxonomy
        # ====================================================================
        tblCategories = @{
            CategoryCode = @{
                Description = 'Stable short code used by imports, reports and exports (for example VOIP, UCAA, SIP).'
                Rule        = 'Len(Trim([CategoryCode])) > 0'
                Text        = 'The category code cannot be blank.'
            }
            CategoryName = @{
                Description = 'Display name of the technical domain.'
                Rule        = 'Len(Trim([CategoryName])) > 0'
                Text        = 'The category name cannot be blank.'
            }
            IsActive = @{
                Description = 'Inactive categories cannot be assigned to new documents or cases (BR-16).'
                Default     = 'True'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp written by the application.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblTechnicians - reference staff records (not login accounts)
        # ====================================================================
        tblTechnicians = @{
            TechnicianCode = @{
                Description = 'Short staff code used as the author/reviewer key (for example T-001).'
                Rule        = 'Len(Trim([TechnicianCode])) > 0'
                Text        = 'The technician code cannot be blank.'
            }
            FullName = @{
                Description = 'Fictional full name. These records are reference data, not login accounts.'
                Rule        = 'Len(Trim([FullName])) > 0'
                Text        = 'The full name cannot be blank.'
            }
            EmailAddress = @{
                Description = 'Optional contact address. No credential is derived from it.'
                Rule        = 'Is Null Or [EmailAddress] Like "*@*.*"'
                Text        = 'The e-mail address must contain an @ and a domain.'
            }
            IsActive = @{
                Description = 'Inactive technicians cannot be selected for new approvals.'
                Default     = 'True'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblDevices - device model reference catalogue
        # ====================================================================
        tblDevices = @{
            Manufacturer = @{
                Description = 'Device vendor: Cisco, Yealink, Poly, EdgeMarc, Adtran, AudioCodes.'
                Rule        = 'Len(Trim([Manufacturer])) > 0'
                Text        = 'The manufacturer cannot be blank.'
            }
            ModelName = @{
                Description = 'Exact model designation used by technicians on site.'
                Rule        = 'Len(Trim([ModelName])) > 0'
                Text        = 'The model name cannot be blank.'
            }
            DeviceType = @{
                Description = 'Functional class: IP Phone, SBC, Router, Gateway, Softphone, ATA, Switch, Firewall.'
                Rule        = 'In("IP Phone","SBC","Router","Gateway","Softphone","ATA","Switch","Firewall","Conference Phone","Video Endpoint")'
                Text        = 'The device type must be one of the supported classes.'
            }
            IsActive = @{
                Description = 'Inactive devices cannot be associated with new procedure versions (BR-16).'
                Default     = 'True'
            }
        }

        # ====================================================================
        # tblDocuments - stable document identity
        # ====================================================================
        tblDocuments = @{
            DocumentCode = @{
                Description = 'Unique repository key. Format DOC-<AREA>-NNN, for example DOC-SIP-001 (BR-01).'
                Rule        = 'Len(Trim([DocumentCode])) > 0'
                Text        = 'The document code cannot be blank.'
            }
            DocumentTitle = @{
                Description = 'Human-readable title shown in every list and report.'
                Rule        = 'Len(Trim([DocumentTitle])) > 0'
                Text        = 'The document title is required (BR-02).'
            }
            CategoryID = @{
                Description = 'Technical domain. Must reference an existing category.'
                Rule        = '> 0'
                Text        = 'A category is required (BR-02).'
            }
            DocumentType = @{
                Description = 'Document classification used by the catalog report.'
                Rule        = 'In("Reference","Runbook","Network Diagram","Configuration Guide","Troubleshooting Guide","Policy","Standard Operating Procedure","Checklist","Vendor Bulletin")'
                Text        = 'The document type must be one of the supported classifications.'
            }
            AuthorID = @{
                Description = 'Technician who owns the document.'
                Rule        = '> 0'
                Text        = 'An author is required.'
            }
            ReviewDueDate = @{
                Description = 'Next scheduled review. Drives the upcoming-reviews tile and the pending-review report.'
                Rule        = 'Is Null Or [ReviewDueDate] > #1/1/2000#'
                Text        = 'The review date must be a real date after 1 January 2000.'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp.'
                Default     = 'Now()'
            }
            IsArchived = @{
                Description = 'Logical archive flag. Archived documents are excluded from default search (BR-18) but retained (BR-32).'
                Default     = 'False'
            }
        }

        # ====================================================================
        # tblDocumentVersions - revision content and workflow state
        # ====================================================================
        tblDocumentVersions = @{
            DocumentID = @{
                Description = 'Owning document identity.'
                Rule        = '> 0'
                Text        = 'A document is required.'
            }
            MajorVersion = @{
                Description = 'Major revision number, starting at 1. Incremented for a breaking change.'
                Rule        = '>= 1'
                Text        = 'The major version must be 1 or greater.'
            }
            MinorVersion = @{
                Description = 'Minor revision number, starting at 0. Incremented for a corrective change.'
                Rule        = '>= 0'
                Text        = 'The minor version cannot be negative.'
            }
            VersionStatus = @{
                Description = 'Workflow state. Only Draft is editable (BR-06).'
                Rule        = 'In("Draft","Under Review","Approved","Archived")'
                Text        = 'The version status must be Draft, Under Review, Approved or Archived.'
                Default     = 'Draft'
            }
            StorageType = @{
                Description = 'InlineText for content held in DocumentContent, LocalFile for a repository path, ExternalLink for an approved HTTPS URL.'
                Rule        = 'In("InlineText","LocalFile","ExternalLink")'
                Text        = 'The storage type must be InlineText, LocalFile or ExternalLink.'
                Default     = 'InlineText'
            }
            DocumentContent = @{
                Description = 'Internal text content. Editable only while the version is Draft.'
            }
            FileLocation = @{
                Description = 'Repository-relative path (LocalFile) or approved https URL (ExternalLink). Validated by modFileManagement (BR-21, BR-22).'
            }
            IsCurrentPublished = @{
                Description = 'Marks the single currently published revision of a document. Maintained transactionally by modVersionControl.'
                Default     = 'False'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp.'
                Default     = 'Now()'
            }
            ApprovedAt = @{
                Description = 'Approval timestamp. Set only by modVersionControl.ApproveVersion (BR-19).'
            }
            ReviewedAt = @{
                Description = 'Review start timestamp. Set when the version enters Under Review.'
            }
        }

        # ====================================================================
        # tblProcedures - SOP identity, one per document
        # ====================================================================
        tblProcedures = @{
            DocumentID = @{
                Description = 'The document identity this procedure structures. One-to-one (UX_Procedures_Document).'
                Rule        = '> 0'
                Text        = 'A procedure must belong to a document.'
            }
            ProcedureCode = @{
                Description = 'Unique SOP key. Format SOP-<AREA>-NNN, for example SOP-SIP-001 (BR-13).'
                Rule        = 'Len(Trim([ProcedureCode])) > 0'
                Text        = 'The procedure code cannot be blank.'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp.'
                Default     = 'Now()'
            }
            IsActive = @{
                Description = 'Inactive procedures are hidden from the default knowledge-base result set.'
                Default     = 'True'
            }
        }

        # ====================================================================
        # tblProcedureVersions - structured SOP content per document version
        # ====================================================================
        tblProcedureVersions = @{
            ProcedureID = @{
                Description = 'Owning procedure.'
                Rule        = '> 0'
                Text        = 'A procedure is required.'
            }
            VersionID = @{
                Description = 'The document version this SOP content belongs to. Unique (UX_ProcedureVersions_Version).'
                Rule        = '> 0'
                Text        = 'A document version is required.'
            }
            EstimatedMinutes = @{
                Description = 'Technician effort estimate for coverage reporting. Not an SLA and never used as one.'
                Rule        = 'Is Null Or [EstimatedMinutes] > 0'
                Text        = 'The estimated duration must be greater than zero when provided.'
            }
        }

        # ====================================================================
        # tblProcedureSteps - ordered troubleshooting steps
        # ====================================================================
        tblProcedureSteps = @{
            ProcedureVersionID = @{
                Description = 'The procedure version these steps belong to.'
                Rule        = '> 0'
                Text        = 'A procedure version is required.'
            }
            StepNumber = @{
                Description = 'Position in the ordered list, starting at 1 and kept dense by modProcedures (BR-14).'
                Rule        = '> 0'
                Text        = 'The step number must be greater than zero (BR-14).'
            }
            StepTitle = @{
                Description = 'Short imperative title, for example "Confirm SIP registrar reachability".'
                Rule        = 'Len(Trim([StepTitle])) > 0'
                Text        = 'The step title cannot be blank.'
            }
            IsMandatory = @{
                Description = 'Mandatory steps must be completed before approval of the procedure (BR-15).'
                Default     = 'True'
            }
        }

        # ====================================================================
        # tblProcedureDevices - version-scoped device coverage
        # ====================================================================
        tblProcedureDevices = @{
            ProcedureVersionID = @{
                Description = 'Version-scoped device coverage.'
                Rule        = '> 0'
                Text        = 'A procedure version is required.'
            }
            DeviceID = @{
                Description = 'Device model covered by this procedure version.'
                Rule        = '> 0'
                Text        = 'A device is required.'
            }
        }

        # ====================================================================
        # tblReferenceCases - read-only Salesforce case projection
        # ====================================================================
        tblReferenceCases = @{
            SalesforceID = @{
                Description = 'Normalised 18-character Salesforce identifier. Unique (BR-26).'
                Rule        = 'Len([SalesforceID]) = 18'
                Text        = 'The Salesforce identifier must be 18 characters after normalisation.'
            }
            CaseNumber = @{
                Description = 'Case number exactly as Salesforce holds it, leading zeros preserved.'
                Rule        = 'Len(Trim([CaseNumber])) > 0'
                Text        = 'The case number cannot be blank.'
            }
            CaseSubject = @{
                Description = 'Case subject. Used by search and by the case-procedure association screen.'
                Rule        = 'Len(Trim([CaseSubject])) > 0'
                Text        = 'The case subject cannot be blank.'
            }
            CaseStatus = @{
                Description = 'Salesforce status, validated against the accepted vocabulary at import time.'
            }
            CasePriority = @{
                Description = 'Salesforce priority, validated against Critical/High/Medium/Low at import time.'
            }
            SourceModifiedAt = @{
                Description = 'Salesforce LastModifiedDate normalised to UTC. The importer compares this column, never ImportedAt (BR-29).'
            }
            ImportedAt = @{
                Description = 'When MTKM last wrote this row. Informational only.'
                Default     = 'Now()'
            }
            IsArchived = @{
                Description = 'Logical archive flag for cases no longer in scope.'
                Default     = 'False'
            }
        }

        # ====================================================================
        # tblCaseProcedures - case to resolving SOP version links
        # ====================================================================
        tblCaseProcedures = @{
            ReferenceCaseID = @{
                Description = 'The reference case.'
                Rule        = '> 0'
                Text        = 'A reference case is required.'
            }
            ProcedureVersionID = @{
                Description = 'The exact procedure revision that resolved the case.'
                Rule        = '> 0'
                Text        = 'A procedure version is required.'
            }
            LinkedAt = @{
                Description = 'When the association was recorded.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblImportHistory - one row per CSV import run
        # ====================================================================
        tblImportHistory = @{
            FileName = @{
                Description = 'File name only, without the directory, so no machine path is stored.'
                Rule        = 'Len(Trim([FileName])) > 0'
                Text        = 'The file name cannot be blank.'
            }
            StartedAt = @{
                Description = 'Import start timestamp.'
                Default     = 'Now()'
            }
            ImportStatus = @{
                Description = 'Completed, CompletedWithErrors, Failed or RolledBack.'
                Rule        = 'In("Completed","CompletedWithErrors","Failed","RolledBack")'
                Text        = 'The import status must be Completed, CompletedWithErrors, Failed or RolledBack.'
                Default     = 'Failed'
            }
            TotalRows = @{
                Description = 'Data rows read from the file, excluding the header.'
                Default     = '0'
            }
            InsertedRows = @{
                Description = 'Rows that produced a new reference case.'
                Default     = '0'
            }
            UpdatedRows = @{
                Description = 'Rows whose source was newer and overwrote the stored case.'
                Default     = '0'
            }
            SkippedRows = @{
                Description = 'Rows whose source was older than, or equal to, the stored case.'
                Default     = '0'
            }
            RejectedRows = @{
                Description = 'Rows that failed validation and produced a tblImportErrors entry.'
                Default     = '0'
            }
        }

        # ====================================================================
        # tblImportErrors - row-level rejection detail
        # ====================================================================
        tblImportErrors = @{
            ImportID = @{
                Description = 'The import run that rejected the row.'
                Rule        = '> 0'
                Text        = 'An import is required.'
            }
            ErrorCode = @{
                Description = 'Stable code such as E-HEADER, E-DATE, E-STATUS, E-LENGTH, E-ID, E-CATEGORY.'
            }
            ErrorDescription = @{
                Description = 'Sanitised explanation. Never contains customer data or a machine path.'
            }
            CreatedAt = @{
                Description = 'Row creation timestamp.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblAuditLog - application action log (not a security control)
        # ====================================================================
        tblAuditLog = @{
            WindowsUser = @{
                Description = 'The Windows account that performed the action, as reported by the operating system.'
            }
            ActionType = @{
                Description = 'Create, Update, Approve, Archive, Import, SettingsChange, Link, Unlink.'
            }
            EntityName = @{
                Description = 'Logical entity name, for example Document, DocumentVersion, Procedure, ReferenceCase.'
            }
            ActionDetails = @{
                Description = 'Bounded, sanitised description of what changed.'
            }
            CreatedAt = @{
                Description = 'When the action was recorded.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblSettings - key/value application configuration
        # ====================================================================
        tblSettings = @{
            SettingKey = @{
                Description = 'Configuration key defined in modConstants.'
                Rule        = 'Len(Trim([SettingKey])) > 0'
                Text        = 'The setting key cannot be blank.'
            }
            SettingDescription = @{
                Description = 'Human explanation shown on frmSettings so an operator knows what the key affects.'
            }
            UpdatedAt = @{
                Description = 'Last write timestamp.'
                Default     = 'Now()'
            }
        }

        # ====================================================================
        # tblImportStaging - raw CSV rows held before the merge
        # ====================================================================
        tblImportStaging = @{
            ImportID = @{
                Description = 'The import run these raw rows belong to.'
                Rule        = '> 0'
                Text        = 'An import is required.'
            }
            SourceRowNumber = @{
                Description = 'Line number in the source file, so a rejection can be located in the CSV.'
                Rule        = '> 0'
                Text        = 'The source row number must be greater than zero.'
            }
            ValidationStatus = @{
                Description = 'Valid, Rejected or Skipped as decided by the validation phase.'
                Rule        = 'Is Null Or In("Valid","Rejected","Skipped")'
                Text        = 'The validation status must be Valid, Rejected or Skipped.'
            }
        }
    }
}
