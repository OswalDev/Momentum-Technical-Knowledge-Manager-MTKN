# Screenshots

Eleven screenshots, one per screen the build actually creates. Every one is a capture of the
running application, taken from
`build\20261211-034035-doc-reader\MomentumTechnicalKnowledgeManager.accdb` with the form open in
form view, the window sized to 1500×900 and the Access window rectangle captured. They are neither
mock-ups nor renderings of the specification.

| File | Form | What it shows |
|---|---|---|
| `frmDashboard.png` | `frmDashboard` | Nine indicator cards with live counts, last-import line, Refresh, and the eight-button navigation row |
| `frmDocuments.png` | `frmDocuments` | 30 documents with column captions, search plus category and status filters, count line, four buttons |
| `frmDocumentDetails.png` | `frmDocumentDetails` | Identity, category shown by name, review date, keywords, current version, version history, five buttons |
| `frmDocumentReader.png` | `frmDocumentReader` | Read-only reader: title, version, identity, people, dates, description, summary, keywords, content |
| `frmProcedures.png` | `frmProcedures` | 20 procedures with captions, filters, count line, three buttons |
| `frmProcedureDetails.png` | `frmProcedureDetails` | Header, version, estimated minutes, objective, ordered steps grid, device coverage grid |
| `frmKnowledgeBase.png` | `frmKnowledgeBase` | 50 results over documents and procedures, kind and category filters |
| `frmReferenceCases.png` | `frmReferenceCases` | 30 cases, status and priority filters, linked-procedures grid with its captions |
| `frmVersionControl.png` | `frmVersionControl` | Version history of one document plus the detail panel of its newest version |
| `frmReports.png` | `frmReports` | Catalogue of the reports with their queries, plus the export guidance line |
| `frmSettings.png` | `frmSettings` | The nine settings with the editor filled from the first row |

The grids are value-list list boxes, which cannot draw `ColumnHeads`, so every caption band is a row
of labels created by the builder and positioned at run time from the list's own `ColumnWidths`
(`modUi.UiListHeaders`). No row is selected on open: a selected row draws as a dark bar that hides
the text it is showing, so the detail panels are filled from the first row by index instead of by
selection.
## The four remaining images: renderings of the specification

The files below are **renderings, not captures**. Their screens have no form in the build — the
Salesforce import pair and the category maintenance screen are not implemented — so there is no
window to photograph.

Each image is drawn by `scripts\Generate-ScreenMockups.ps1`, and every row in it is read from the
built database through the saved QueryDef the screen would call, so the layout and the data can be
reviewed even though the form does not exist.

| File | Screen | What it is |
|---|---|---|
| `09-import-salesforce.png` | `frmImportSalesforce` | Rendering of the specification |
| `10-import-history.png` | `frmImportHistory` | Rendering of the specification |
| `13-categories.png` | `frmCategories` | Rendering of the specification |
| `14-pdf-report.png` | An exported PDF report | Rendering of the specification |

## Reproducing the captures

```powershell
.\scripts\Build-All.ps1
```

The eleven forms are created by `scripts\Build-Forms.ps1` (the dashboard) and
`scripts\Build-OperationalForms.ps1` (the other ten). Both drive the database through
`Access.Application`. Opening the file by hand first needs **Enable Content** on the message bar, or
VBA stays disabled and every grid comes up empty.

## Reproducing the renderings

```powershell
.\scripts\Generate-ScreenMockups.ps1
```

It reads the database recorded by `build/latest-build.json` (or the one passed with `-DatabasePath`),
runs the saved QueryDefs behind each screen, writes the four PNGs into `screenshots\` and logs
through the shared build log. It exits 0 when every screen is rendered and 1 when any of them fails.

## Status

| Item | Status |
|---|---|
| The eleven screens listed above | Captured from the running application |
| `09`, `10`, `13`, `14` | Renderings of the specification, drawn from real rows of the built database |
| Any other screen named in the specification | Does not exist; there is nothing to capture |
