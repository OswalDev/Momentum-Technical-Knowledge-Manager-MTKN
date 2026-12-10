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

## The other thirteen images: renderings of the specification

The thirteen files below are **renderings of the specification, not captures of a running
application**. The forms do not exist: `Build-Forms.ps1` creates `frmDashboard` and nothing else, so
there is no window to photograph.

Each image is drawn by `scripts\Generate-ScreenMockups.ps1` in the same visual language as the one
form the application does have, and every row in it is read from the built database through the
saved QueryDef the screen would call. The reader can judge the layout and check the query against
real data; the image is not evidence that the form exists, and it is never presented as such.

| File | Screen | What it is |
|---|---|---|
| `02-documents.png` | `frmDocuments` | Rendering of the specification |
| `03-document-details.png` | `frmDocumentDetails` | Rendering of the specification |
| `04-procedures.png` | `frmProcedures` | Rendering of the specification |
| `05-procedure-details.png` | `frmProcedureDetails` | Rendering of the specification |
| `06-knowledge-base.png` | `frmKnowledgeBase` | Rendering of the specification |
| `07-version-control.png` | `frmVersionControl` | Rendering of the specification |
| `08-reference-cases.png` | `frmReferenceCases` | Rendering of the specification |
| `09-import-salesforce.png` | `frmImportSalesforce` | Rendering of the specification |
| `10-import-history.png` | `frmImportHistory` | Rendering of the specification |
| `11-reports.png` | `frmReports` | Rendering of the specification |
| `12-settings.png` | `frmSettings` | Rendering of the specification |
| `13-categories.png` | `frmCategories` | Rendering of the specification |
| `14-pdf-report.png` | An exported PDF report | Rendering of the specification — `src/reports/` is empty |

They are built from `scripts/lib/Mtkm.Mockup.ps1` (canvas, window band, window frame),
`Mtkm.MockupControls.ps1` (inputs, buttons, pills, grids, fields, cards, navigation panel and
status bar), `Mtkm.MockupData.ps1` (saved QueryDef reader with all parameters bound) and the three
screen libraries `Mtkm.MockupScreensLists.ps1`, `Mtkm.MockupScreensDetail.ps1` and
`Mtkm.MockupScreensWork.ps1`. Empty panels in these images say so in words — `No staging rows were
retained for this run.`, `This run rejected no rows.` — rather than falling back to the grid's
"no records match the current filters", which would be false for a panel that has no filters.

`docs/generated/05-pantallas-preview.html` renders eight of the screens from their live queries, and
says above the first window that it is a rendering of the specification rather than a screenshot.
It is not a substitute for one either.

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

## Reproducing the renderings

```powershell
.\scripts\Generate-ScreenMockups.ps1
```

It reads the database recorded by `build/latest-build.json` (or the one passed with `-DatabasePath`),
runs the saved QueryDefs behind each screen, writes the thirteen PNGs into `screenshots\` and logs
through the shared build log. It exits 0 when every screen is rendered and 1 when any of them fails;
a failure is reported with the screen name and the message rather than skipped.

## Status

| Item | Status |
|---|---|
| `01-frmDashboard.png` | Captured from the running application |
| `02`…`14` | Renderings of the specification, drawn from real rows of the built database |
| Any other application form | Does not exist; there is nothing to capture |
