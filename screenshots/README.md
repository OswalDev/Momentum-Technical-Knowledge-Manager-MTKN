# Screenshots

**This directory is intentionally empty of images.**

The delivery machine has no Microsoft Access installation, so the MTKM application was never
started here and no authentic screenshot of the running user interface exists. Fabricating one —
a mock-up, a rendered HTML approximation, or an image of a similar application — would
misrepresent the state of the deliverable, so none is included.

## How to produce the real screenshots

On a machine with Microsoft Access (2016 / 2019 / 2021 / Microsoft 365 Apps, desktop):

```powershell
# 1. Build the database
.\scripts\Build-AccessDatabase.ps1

# 2. Open the built database
Start-Process -FilePath "<repo>\build\MomentumTechnicalKnowledgeManager.accdb"

# 3. Capture each screen
```

Required captures, one file per screen, named exactly as below so that
`docs/user/01-manual-usuario.md` references stay valid:

| File | Screen | What must be visible |
|---|---|---|
| `01-dashboard.png` | `frmDashboard` | KPI cards with non-zero values, status distribution, recent documents, navigation sidebar |
| `02-documents.png` | `frmDocuments` | Search bar, filtered grid, status indicators |
| `03-document-details.png` | `frmDocumentDetails` | Metadata panel, version list, action buttons |
| `04-procedures.png` | `frmProcedures` | Procedure grid with approval status |
| `05-procedure-details.png` | `frmProcedureDetails` | SOP header, objective/scope/symptoms, ordered steps subform |
| `06-knowledge-base.png` | `frmKnowledgeBase` | Multi-field filter panel and combined result grid |
| `07-version-control.png` | `frmVersionControl` | Version history with status column and current-published marker |
| `08-reference-cases.png` | `frmReferenceCases` | Case grid with import date |
| `09-import-salesforce.png` | `frmImportSalesforce` | File picker, preview, validation summary |
| `10-import-history.png` | `frmImportHistory` | Import runs with inserted/updated/skipped/rejected counts |
| `11-reports.png` | `frmReports` | Report catalogue and export buttons |
| `12-settings.png` | `frmSettings` | Repository and export paths, review period |
| `13-categories.png` | `frmCategories` | Catalogue maintenance grid |
| `14-pdf-report.png` | Exported PDF | A generated PDF report opened in a viewer |

Suggested capture method that keeps the window at the supported resolutions:

```powershell
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$bounds = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
$bitmap = New-Object System.Drawing.Bitmap $bounds.Width, $bounds.Height
$graphics = [System.Drawing.Graphics]::FromImage($bitmap)
$graphics.CopyFromScreen($bounds.Location, [System.Drawing.Point]::Empty, $bounds.Size)
$bitmap.Save("<repo>\screenshots\01-dashboard.png", [System.Drawing.Imaging.ImageFormat]::Png)
$graphics.Dispose(); $bitmap.Dispose()
```

Take the dashboard capture at 1366×768 and at 1440×900 to demonstrate both supported resolutions.

## Status

| Item | Status |
|---|---|
| Runtime screenshots captured | **BLOCKED** — Microsoft Access not installed on the delivery machine |
| Evidence | `build/environment-report.json`: `Access InstallRoot` FAIL, `Access Executable` FAIL, `COM AccessApplication` FAIL `0x80040154` |
