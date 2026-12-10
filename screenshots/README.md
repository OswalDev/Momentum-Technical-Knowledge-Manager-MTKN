# Screenshots

One real screenshot exists, and it is a capture of the running application.

| File | Screen | Captured | Window |
|---|---|---|---|
| `01-frmDashboard.png` | `frmDashboard` | 2026-12-10 16:33 | 796×725, the Access window cropped to its own rectangle |

It was produced from `build/20261210-162427-final2/MomentumTechnicalKnowledgeManager.accdb`, opened
through `Access.Application` with `Visible = $true` so that the database started through its own
`StartupForm` — the same path a double-click takes. The window was then sized to the form and
captured with `Graphics.CopyFromScreen` over the `OMain` window rectangle. It is not a mock-up, not
a rendering of the HTML preview, and not a screenshot of another application.

What it shows: three rows of three indicator cards, each with its caption and its value
(`Documents 30`, `Published 30`, `Drafts 1`, `Awaiting review 1`, `Approved SOPs 20`,
`Reference cases 30`, `Linked cases 30`, `Reviews due (30d) 5`, `Archived excluded (BR-18) Yes`),
the last-import line, the status line and the Refresh button. The values were read back from the
open form at the same moment and match the capture; they are listed in
`tests/results/TEST-RESULTS.md` §3.5.

## The other thirteen captures

`docs/user/01-manual-usuario.md` will reference the files below. They do not exist, because the
screens they show do not exist: `Build-Forms.ps1` creates `frmDashboard` and nothing else.

| File | Screen | State |
|---|---|---|
| `02-documents.png` | `frmDocuments` | Not built |
| `03-document-details.png` | `frmDocumentDetails` | Not built |
| `04-procedures.png` | `frmProcedures` | Not built |
| `05-procedure-details.png` | `frmProcedureDetails` | Not built |
| `06-knowledge-base.png` | `frmKnowledgeBase` | Not built |
| `07-version-control.png` | `frmVersionControl` | Not built |
| `08-reference-cases.png` | `frmReferenceCases` | Not built |
| `09-import-salesforce.png` | `frmImportSalesforce` | Not built |
| `10-import-history.png` | `frmImportHistory` | Not built |
| `11-reports.png` | `frmReports` | Not built |
| `12-settings.png` | `frmSettings` | Not built |
| `13-categories.png` | `frmCategories` | Not built |
| `14-pdf-report.png` | An exported PDF report | Not built — `src/reports/` is empty |

`docs/generated/05-pantallas-preview.html` renders those screens from their live queries, and says
above the first window that it is a rendering of the specification rather than a screenshot. It is
not a substitute for one and this directory does not present it as such.

## Reproducing the capture

```powershell
.\scripts\Build-All.ps1
.\scripts\Capture-DashboardScreenshot.ps1
```

The script opens the newest build through its `StartupForm`, reads every label back with
`Application.Eval`, aborts if the status line reports an error, then sizes the Access window to the
form and captures its rectangle — not the desktop. A maximised 2560-pixel window around a 736-point
form is mostly empty grey, and the reader cannot tell what the screen actually looks like.

Note the one manual step when opening the file by hand: Access shows the message bar and disables
VBA unless the folder is a trusted location, so click **Enable Content** before capturing, otherwise
the cards read zero. The automation route used for `01-frmDashboard.png` is not subject to that
warning, which is why the numbers in the capture are the real ones.

## Status

| Item | Status |
|---|---|
| `01-frmDashboard.png` | Captured from the running application |
| Any other screen | Does not exist; the form does not exist either |
