<!-- Documento generado por scripts/Build-Documentation.ps1.
     No editar a mano: los cambios se pierden en la siguiente generaciÃ³n. -->

# Inventario de mÃ³dulos VBA

Generado: 2026-12-11 03:54

Los mÃ³dulos se importan en la base de datos desde los ficheros .bas versionados. El inventario siguiente se obtiene leyendo esos ficheros, de modo que no puede desviarse de lo que realmente se compila.

## modAudit

Fichero: modAudit.bas (117 lÃ­neas). Procedimientos pÃºblicos y privados: 3.

| Procedimiento |
| --- |
| CurrentWindowsUser |
| WriteAuditEntry |
| DescribeChange |

## modBusinessRules

Fichero: modBusinessRules.bas (286 lÃ­neas). Procedimientos pÃºblicos y privados: 8.

| Procedimiento |
| --- |
| IsDocumentCodeAvailable |
| IsProcedureCodeAvailable |
| CurrentPublishedVersionCount |
| CanApproveVersion |
| PromoteVersion |
| IsStepNumberAvailable |
| ArchivedExcludedFromSearch |
| IsActiveReferenceSelectable |

## modDashboard

Fichero: modDashboard.bas (132 lÃ­neas). Procedimientos pÃºblicos y privados: 4.

| Procedimiento |
| --- |
| LoadCounters |
| ToLong |
| FormatLastImport |
| RecordDashboardView |

## modDataAccess

Fichero: modDataAccess.bas (234 lÃ­neas). Procedimientos pÃºblicos y privados: 5.

| Procedimiento |
| --- |
| OpenParameterisedQuery |
| ParameterIsDeclared |
| TrimParameterName |
| ReadScalarLong |
| BuildParameterDictionary |

## modNavigation

Fichero: modNavigation.bas (80 lÃ­neas). Procedimientos pÃºblicos y privados: 11.

| Procedimiento |
| --- |
| NavigateTo |
| OpenDocuments |
| OpenProcedures |
| OpenKnowledgeBase |
| OpenReferenceCases |
| OpenVersionControl |
| OpenReports |
| OpenSettings |
| OpenDashboard |
| OpenDocumentDetails |
| OpenDocumentReader |

## modUi

Fichero: modUi.bas (440 lÃ­neas). Procedimientos pÃºblicos y privados: 14.

| Procedimiento |
| --- |
| UiOpenQuery |
| UiBindParameters |
| UiCell |
| UiFillList |
| UiFillCombo |
| UiSelectedId |
| UiNavigate |
| UiText |
| UiDateOrNull |
| UiResolveDocumentFile |
| UiReadTextFile |
| UiOpenStoredFile |
| UiEnsureFolder |
| UiExportReport |

