<!-- Documento generado por scripts/Build-Documentation.ps1.
     No editar a mano: los cambios se pierden en la siguiente generaciÃ³n. -->

# CatÃ¡logo de consultas

Generado: 2026-12-11 03:54

El manifiesto declara 68 consultas guardadas, agrupadas por mÃ³dulo funcional. Cada consulta se instala como QueryDef y es la Ãºnica forma en que la aplicaciÃ³n lee datos: no se construye SQL a partir de texto escrito por el usuario.

## MÃ³dulo audit

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryAuditEntityTypes | audit.sql | â€” | Distinct entity names present in the log. |
| qryAuditRecent | audit.sql | â€” | Twenty most recent audited actions. |
| qryAuditSummary | audit.sql | â€” | Action counts by type. |
| qryAuditTrail | audit.sql | DateFrom, DateTo, EntityName, WindowsUser | Filtered audit view for the audit history report. |
| qryAuditUsers | audit.sql | â€” | Distinct Windows users present in the log. |

## MÃ³dulo cases

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryCaseBySalesforceId | cases.sql | SalesforceID | Merge-phase lookup and timestamp comparison (BR-29). |
| qryCaseNumberExists | cases.sql | CaseNumber, SalesforceID | Secondary duplicate guard on case number (BR-26). |
| qryCaseProcedureAssociationReport | cases.sql | â€” | Case-to-procedure associations for the association report. |
| qryCaseProcedures | cases.sql | ReferenceCaseID | SOP versions associated with one case. |
| qryProcedureCases | cases.sql | ProcedureVersionID | Cases resolved by one procedure version. |
| qryReferenceCaseDetail | cases.sql | ReferenceCaseID | Full case projection for the case detail screen. |
| qryReferenceCasesList | cases.sql | SearchText, StatusFilter, PriorityFilter, CategoryID, IncludeArchived, LinkedOnly | Searchable Salesforce case register with link counts. |

## MÃ³dulo dashboard

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryDashboardCounters | qryDashboardCounters.sql | â€” | Nine dashboard KPIs for the current, non-archived repository. |
| qryDashboardDocumentsByCategory | qryDashboardDocumentsByCategory.sql | â€” | Document count per category, including empty categories. |
| qryDashboardRecentlyUpdated | qryDashboardRecentlyUpdated.sql | â€” | Ten most recently touched versions with document and technician resolved. |
| qryDashboardStatusDistribution | qryDashboardStatusDistribution.sql | â€” | Version count for each of the four workflow states, always all four. |
| qryDashboardUpcomingReviews | qryDashboardUpcomingReviews.sql | â€” | Documents due or overdue for review within 30 days. |

## MÃ³dulo documents

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryCurrentPublishedVersions | documents.sql | â€” | The single published revision of every non-archived document. |
| qryDocumentCodeExists | documents.sql | DocumentCode, ExcludeDocumentID | Duplicate document code guard (BR-01). |
| qryDocumentsByCategory | documents.sql | â€” | Count and age profile per category. |
| qryDocumentsCatalog | documents.sql | â€” | Complete document inventory including archived rows. |
| qryDocumentsList | qryDocumentsList.sql | SearchText, CategoryID, StatusFilter, IncludeArchived | Searchable document register with current published version resolved. |
| qryDocumentsPendingReview | documents.sql | â€” | Versions awaiting a review decision with waiting age. |
| qryDocumentVersionContent | documents.sql | VersionID | Readable metadata and stored content for one document version. |
| qryDocumentVersions | documents.sql | DocumentID | All versions of one document, newest first. |
| qryPublishedDocuments | documents.sql | â€” | Currently published documents with review-overdue flag. |

## MÃ³dulo import

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryImportErrors | cases.sql | ImportID | Row-level rejection detail for one import. |
| qryImportHistoryList | cases.sql | â€” | Import runs newest first with duration and error count. |
| qryImportStagingForRun | cases.sql | ImportID | Raw staged rows of one import run. |
| qryImportSummary | cases.sql | â€” | Per-import volume split with the bucket integrity check. |

## MÃ³dulo knowledge

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryKnowledgeBaseSearch | knowledgebase.sql | SearchText, CategoryID, ResultKind, ServiceText, ProtocolText, Manufacturer, ModelName | Unified technical search across published documents and SOPs (BR-17). |
| qryLookupManufacturers | knowledgebase.sql | â€” | Distinct manufacturers of active devices. |
| qryLookupModels | knowledgebase.sql | Manufacturer | Device models filtered by manufacturer. |
| qryLookupProtocols | knowledgebase.sql | â€” | Protocol vocabulary for the knowledge-base filter (fixed reference list). |
| qryLookupServices | knowledgebase.sql | â€” | Service vocabulary for the knowledge-base filter (active categories). |

## MÃ³dulo lookups

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryLookupCasePriorities | lookups.sql | â€” | Case priority vocabulary matching the CSV contract. |
| qryLookupCaseStatuses | lookups.sql | â€” | Case status vocabulary matching the CSV contract. |
| qryLookupCategories | lookups.sql | IncludeInactive | Category combo source (BR-16 hides inactive by default). |
| qryLookupDevices | lookups.sql | IncludeInactive | Device combo source. |
| qryLookupDocumentTypes | lookups.sql | â€” | Document type vocabulary mirroring the field validation rule. |
| qryLookupStorageTypes | lookups.sql | â€” | Storage type vocabulary. |
| qryLookupTechnicians | lookups.sql | IncludeInactive | Technician combo source for authors and reviewers. |
| qryLookupVersionStatuses | lookups.sql | â€” | Workflow state vocabulary. |

## MÃ³dulo procedures

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryProcedureCodeExists | procedures.sql | ProcedureCode, ExcludeProcedureID | Duplicate procedure code guard (BR-13). |
| qryProcedureCoverage | procedures.sql | â€” | Coverage matrix per device model. |
| qryProcedureDetail | procedures.sql | ProcedureVersionID | Full structured SOP payload for one procedure version. |
| qryProcedureDevices | procedures.sql | ProcedureVersionID | Device coverage of one procedure version. |
| qryProceduresList | procedures.sql | SearchText, CategoryID, StatusFilter, IncludeInactive | SOP register with step and device counts. |
| qryProcedureSteps | procedures.sql | ProcedureVersionID | Ordered steps of one procedure version. |
| qryProcedureVersionByDocumentVersion | procedures.sql | VersionID | SOP structure behind a document version, with step counts (BR-15). |
| qryProcedureVersionExists | procedures.sql | VersionID | One-to-one guard between document version and SOP content. |

## MÃ³dulo reports

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryReportAuditHistory | reports.sql | â€” | Audit rows formatted for print. |
| qryReportDocumentCatalog | reports.sql | â€” | Flat catalogue for the document catalogue report and XLSX export. |
| qryReportDocumentsPendingReview | reports.sql | â€” | Printable review agenda with waiting age. |
| qryReportImportSummaries | reports.sql | â€” | Import runs with bucket integrity check, for print. |
| qryReportProcedureCoverage | reports.sql | â€” | Completeness metrics per published SOP. |
| qryReportSopDetails | reports.sql | â€” | Header rows for the SOP details report. |
| qryReportSopDevices | reports.sql | â€” | Device coverage rows for the SOP details report. |
| qryReportSopRegister | reports.sql | â€” | Register of every SOP with workflow state. |
| qryReportSopSteps | reports.sql | â€” | Step rows for the SOP details report subreport. |

## MÃ³dulo settings

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qrySettingsList | lookups.sql | â€” | Configuration rows for the settings screen. |

## MÃ³dulo versions

| Consulta | Fichero | ParÃ¡metros | PropÃ³sito |
| --- | --- | --- | --- |
| qryCurrentPublishedVersionOf | versions.sql | DocumentID | The version the approval transaction must supersede. |
| qryNextVersionNumber | versions.sql | DocumentID | Highest Major/Minor in use, read inside the approval transaction. |
| qryPublishedVersionCount | versions.sql | DocumentID | Invariant probe for the single-published-version rule (BR-10). |
| qryVersionDetail | versions.sql | VersionID | One version in full including stored content. |
| qryVersionExists | versions.sql | DocumentID, MajorVersion, MinorVersion | Duplicate version-number guard (BR-05). |
| qryVersionHistory | versions.sql | DocumentID | Full version history of one document. |
| qryVersionHistoryReport | versions.sql | â€” | Unfiltered version history across all documents. |

