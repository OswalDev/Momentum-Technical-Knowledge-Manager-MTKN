<#
.SYNOPSIS
    Renders the MTKM screen preview as a self-contained HTML document.

.DESCRIPTION
    One static file, no dependencies, no build step: it can be opened from disk and it
    prints to PDF, which is what a review or an academic annex needs.

    The geometry and colours are not invented here. Both come from the shared library —
    New-MtkmPalette and Get-MtkmLayout — which is the same source the form generators
    use, so the preview and the eventual Access forms cannot drift apart on colour or
    spacing without the difference showing up in this file.

    Every cell is the value DAO returned from the built database. Text goes through
    [System.Net.WebUtility]::HtmlEncode before it reaches the document.

.NOTES
    Dot-sourced by scripts/lib/Mtkm.Common.ps1.
#>

function ConvertTo-MtkmTwipsToPixels {
    <#
    .SYNOPSIS
        Converts Access twips to CSS pixels at 96 dpi.
    .DESCRIPTION
        One inch is 1440 twips and 96 CSS pixels, so the divisor is 15. The Access form
        generators position in twips; the browser needs pixels.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][int]$Twips)
    return [int][math]::Round($Twips / 15.0)
}

function ConvertTo-MtkmLabel {
    <#
    .SYNOPSIS
        Turns a query column name into a human label: PublishedDocuments -> Published documents.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Name)

    $spaced = [regex]::Replace($Name, '(?<=[a-z0-9])(?=[A-Z])', ' ')
    $spaced = $spaced -replace '_', ' '
    return $spaced.Substring(0, 1).ToUpperInvariant() + $spaced.Substring(1)
}

function Get-MtkmScreenPreviewCss {
    <#
    .SYNOPSIS
        Builds the stylesheet from the shared palette and layout constants.
    #>
    [CmdletBinding()]
    param()

    $palette = New-MtkmPalette
    $layout = Get-MtkmLayout

    $sidebar = ConvertTo-MtkmTwipsToPixels -Twips $layout.SidebarWidth
    $headerPx = ConvertTo-MtkmTwipsToPixels -Twips $layout.HeaderHeight
    $cardW = ConvertTo-MtkmTwipsToPixels -Twips $layout.CardWidth
    $cardH = ConvertTo-MtkmTwipsToPixels -Twips $layout.CardHeight
    $cardGap = ConvertTo-MtkmTwipsToPixels -Twips $layout.CardGap
    $margin = ConvertTo-MtkmTwipsToPixels -Twips $layout.Margin
    $frameW = ConvertTo-MtkmTwipsToPixels -Twips $layout.FormWidth

    $values = @{
        Sidebar  = $sidebar
        Header   = $headerPx
        CardW    = $cardW
        CardH    = $cardH
        CardGap  = $cardGap
        Margin   = $margin
        FrameW   = $frameW
    }

    $css = @'
:root {
  --navy: __NAVY__;
  --blue: __BLUE__;
  --blue2: __BLUE2__;
  --bg: __BG__;
  --surface: __SURFACE__;
  --text: __TEXT__;
  --text2: __TEXT2__;
  --ok: __OK__;
  --warn: __WARN__;
  --err: __ERR__;
  --border: __BORDER__;
  --sidebar-active: __SIDEBARACTIVE__;
  --muted: __DISABLED__;
  --sidebar-w: __SIDEBAR__px;
  --header-h: __HEADER__px;
  --card-w: __CARDW__px;
  --card-h: __CARDH__px;
  --card-gap: __CARDGAP__px;
  --margin: __MARGIN__px;
  --frame-w: __FRAMEW__px;
}
* { box-sizing: border-box; }
body {
  margin: 0;
  padding: 28px;
  background: #0f1b26;
  font-family: 'Segoe UI', 'Segoe UI Web (West European)', Tahoma, sans-serif;
  color: var(--text);
}
.doc-head { max-width: var(--frame-w); margin: 0 auto 26px; color: #e8eef5; }
.doc-head h1 { font-size: 22px; margin: 0 0 8px; font-weight: 600; letter-spacing: .2px; }
.doc-head p { margin: 0 0 6px; font-size: 13px; line-height: 1.55; color: #b7c6d4; }
.doc-head .meta { font-size: 12px; color: #8ea3b6; font-family: Consolas, monospace; }
.badge-warn {
  display: inline-block; margin: 10px 0 0; padding: 7px 12px; border-radius: 4px;
  background: rgba(217,119,6,.16); border: 1px solid rgba(217,119,6,.5);
  color: #f0b268; font-size: 12.5px; line-height: 1.5;
}
.screen { max-width: var(--frame-w); margin: 0 auto 34px; }
.screen-caption {
  color: #cbd8e4; font-size: 12px; margin: 0 0 8px 2px; font-family: Consolas, monospace;
}
.frame {
  width: var(--frame-w); height: 700px; overflow: hidden; display: flex;
  background: var(--bg); border: 1px solid #2c3e50; border-radius: 3px;
  box-shadow: 0 10px 30px rgba(0,0,0,.45);
}
.sidebar {
  width: var(--sidebar-w); flex: 0 0 var(--sidebar-w); background: var(--navy);
  padding: 14px 12px; color: #cfe0ee; display: flex; flex-direction: column; gap: 3px;
}
.brand {
  font-size: 14px; font-weight: 700; color: #fff; letter-spacing: .4px;
  padding: 4px 8px 14px; border-bottom: 1px solid rgba(255,255,255,.14); margin-bottom: 10px;
}
.brand small { display: block; font-size: 9.5px; font-weight: 400; color: #8fb0cb; letter-spacing: .3px; margin-top: 4px; }
.nav-item { font-size: 12px; padding: 8px 10px; border-radius: 3px; color: #cfe0ee; }
.nav-item.active { background: var(--sidebar-active); color: #fff; font-weight: 600; }
.main { flex: 1 1 auto; display: flex; flex-direction: column; min-width: 0; }
.header {
  height: var(--header-h); flex: 0 0 var(--header-h); background: var(--surface);
  border-bottom: 1px solid var(--border); padding: 10px 18px; display: flex;
  align-items: center; justify-content: space-between;
}
.header h2 { margin: 0; font-size: 17px; font-weight: 600; color: var(--text); }
.header .form-name { font-size: 11px; color: var(--text2); font-family: Consolas, monospace; }
/* The window is the specified 700px, but the content area scrolls: a dashboard
   with nine indicators and four grids does not fit in 700px, and hiding the
   overflow would silently drop the last two sections. */
.content { flex: 1 1 auto; overflow-y: auto; padding: var(--margin); }
.blurb { font-size: 11.5px; color: var(--text2); margin: 0 0 10px; }
.cards { display: flex; flex-wrap: wrap; gap: var(--card-gap); margin-bottom: 12px; }
.card {
  width: var(--card-w); height: var(--card-h); background: var(--surface);
  border: 1px solid var(--border); border-radius: 3px; padding: 10px 12px;
  display: flex; flex-direction: column; justify-content: center;
}
.card .value { font-size: 24px; font-weight: 700; color: var(--blue); line-height: 1; }
.card .value.small { font-size: 13px; font-weight: 600; line-height: 1.25; word-break: break-word; }
.card .label { font-size: 10px; color: var(--text2); text-transform: uppercase; letter-spacing: .6px; margin-top: 8px; }
.section { margin-bottom: 12px; }
.section h3 {
  font-size: 11px; text-transform: uppercase; letter-spacing: .7px; color: var(--text2);
  margin: 0 0 5px; font-weight: 600;
}
.section h3 span.q { color: var(--muted); font-family: Consolas, monospace; text-transform: none; letter-spacing: 0; }
table { width: 100%; border-collapse: collapse; background: var(--surface); border: 1px solid var(--border); }
th {
  text-align: left; font-size: 9.5px; text-transform: uppercase; letter-spacing: .5px;
  color: var(--text2); background: #eef2f6; padding: 4px 7px; border-bottom: 1px solid var(--border);
  white-space: nowrap;
}
td { font-size: 11px; padding: 4px 7px; border-bottom: 1px solid #eef2f6; color: var(--text); }
tr:last-child td { border-bottom: 0; }
td.num { text-align: right; font-variant-numeric: tabular-nums; }
tr:nth-child(even) td { background: #fbfcfd; }
.note { font-size: 10.5px; color: var(--text2); margin-top: 4px; }
.err {
  font-size: 11px; color: var(--err); background: #fdf2f1; border: 1px solid #f3c9c5;
  padding: 6px 8px; border-radius: 3px;
}
.empty { font-size: 11px; color: var(--err); background: #fdf2f1; border: 1px solid #f3c9c5; padding: 6px 8px; border-radius: 3px; }
.footer { max-width: var(--frame-w); margin: 0 auto; color: #8ea3b6; font-size: 11.5px; line-height: 1.6; }
@media print {
  body { background: #fff; padding: 0; }
  .doc-head, .screen-caption, .footer { color: #000; }
  /* On paper the window expands to its content, so nothing is clipped. */
  .frame { box-shadow: none; border-color: #999; height: auto; }
  .content { overflow: visible; }
  .screen { page-break-after: always; }
}
'@

    $map = [ordered]@{
        '__NAVY__'          = $palette.Hex['PrimaryNavy']
        '__BLUE__'          = $palette.Hex['PrimaryBlue']
        '__BLUE2__'         = $palette.Hex['SecondaryBlue']
        '__BG__'            = $palette.Hex['Background']
        '__SURFACE__'       = $palette.Hex['Surface']
        '__TEXT__'          = $palette.Hex['TextPrimary']
        '__TEXT2__'         = $palette.Hex['TextSecondary']
        '__OK__'            = $palette.Hex['Success']
        '__WARN__'          = $palette.Hex['Warning']
        '__ERR__'           = $palette.Hex['Error']
        '__BORDER__'        = $palette.Hex['Border']
        '__SIDEBARACTIVE__' = $palette.Hex['SidebarActive']
        '__DISABLED__'      = $palette.Hex['DisabledText']
        '__SIDEBAR__'       = [string]$values.Sidebar
        '__HEADER__'        = [string]$values.Header
        '__CARDW__'         = [string]$values.CardW
        '__CARDH__'         = [string]$values.CardH
        '__CARDGAP__'       = [string]$values.CardGap
        '__MARGIN__'        = [string]$values.Margin
        '__FRAMEW__'        = [string]$values.FrameW
    }
    foreach ($token in $map.Keys) { $css = $css.Replace($token, $map[$token]) }

    return $css
}
function New-MtkmCardBlock {
    <#
    .SYNOPSIS
        Renders a cards section: one row of indicators read from a single-row query.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Section)

    $encode = [System.Net.WebUtility]
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('<div class="section">')
    [void]$sb.AppendLine(('  <h3>{0} <span class="q">{1}</span></h3>' -f
        $encode::HtmlEncode($Section.Heading), $encode::HtmlEncode($Section.Query)))

    if ($Section.Error) {
        [void]$sb.AppendLine(('    <div class="err">{0}</div>' -f $encode::HtmlEncode($Section.Error)))
    } elseif ($Section.TotalRows -eq 0) {
        [void]$sb.AppendLine('    <div class="empty">The query returned no row.</div>')
    } else {
        $row = $Section.Rows[0]
        [void]$sb.AppendLine('  <div class="cards">')
        foreach ($property in $row.PSObject.Properties) {
            # A timestamp is a legitimate value in this query (LastImportAt) but it is
            # 19 characters wide and does not fit a 208px card at 24px. Narrow values
            # keep the KPI size; long ones drop to a readable body size.
            $text = [string]$property.Value
            $valueClass = if ($text.Length -gt 8) { 'value small' } else { 'value' }
            [void]$sb.AppendLine(('    <div class="card"><div class="{2}">{0}</div><div class="label">{1}</div></div>' -f
                $encode::HtmlEncode($text), $encode::HtmlEncode((ConvertTo-MtkmLabel -Name $property.Name)), $valueClass))
        }
        [void]$sb.AppendLine('  </div>')
    }
    [void]$sb.AppendLine('</div>')

    return $sb.ToString()
}

function New-MtkmTableBlock {
    <#
    .SYNOPSIS
        Renders a table section from the rows the QueryDef returned.

    .DESCRIPTION
        Numeric cells are right-aligned so counts line up, and a truncated list says how
        many rows it is showing out of how many exist. An empty result is rendered in the
        error colour rather than as a blank table: a list screen that returns nothing is a
        defect, and the page should look like one.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][object]$Section)

    $encode = [System.Net.WebUtility]
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('<div class="section">')
    [void]$sb.AppendLine(('  <h3>{0} <span class="q">{1}</span></h3>' -f
        $encode::HtmlEncode($Section.Heading), $encode::HtmlEncode($Section.Query)))

    if ($Section.Error) {
        [void]$sb.AppendLine(('    <div class="err">{0}</div>' -f $encode::HtmlEncode($Section.Error)))
        [void]$sb.AppendLine('</div>')
        return $sb.ToString()
    }

    if ($Section.TotalRows -eq 0) {
        [void]$sb.AppendLine('    <div class="empty">The query returned 0 rows with these filters.</div>')
        [void]$sb.AppendLine('</div>')
        return $sb.ToString()
    }

    [void]$sb.AppendLine('  <table>')
    [void]$sb.Append('    <thead><tr>')
    foreach ($column in $Section.Columns) {
        [void]$sb.Append(('<th>{0}</th>' -f $encode::HtmlEncode((ConvertTo-MtkmLabel -Name $column))))
    }
    [void]$sb.AppendLine('</tr></thead>')
    [void]$sb.AppendLine('    <tbody>')

    foreach ($row in $Section.Rows) {
        [void]$sb.Append('      <tr>')
        foreach ($column in $Section.Columns) {
            $value = [string]$row.$column
            $cssClass = if ($value -match '^-?\d+([.,]\d+)?$') { ' class="num"' } else { '' }
            [void]$sb.Append(('<td{0}>{1}</td>' -f $cssClass, $encode::HtmlEncode($value)))
        }
        [void]$sb.AppendLine('</tr>')
    }

    [void]$sb.AppendLine('    </tbody>')
    [void]$sb.AppendLine('  </table>')

    if ($Section.TotalRows -gt $Section.Rows.Count) {
        [void]$sb.AppendLine(('  <div class="note">Showing {0} of {1} rows.</div>' -f $Section.Rows.Count, $Section.TotalRows))
    } else {
        [void]$sb.AppendLine(('  <div class="note">{0} row(s).</div>' -f $Section.TotalRows))
    }

    [void]$sb.AppendLine('</div>')
    return $sb.ToString()
}

function New-MtkmScreenFrame {
    <#
    .SYNOPSIS
        Renders one screen inside the 1366x700 window frame the layout specifies.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object]$Screen,
        [Parameter(Mandatory)][object[]]$AllScreens,
        [Parameter(Mandatory)][string]$AppTitle
    )

    $encode = [System.Net.WebUtility]
    $definition = $Screen.Definition
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('<div class="screen">')
    [void]$sb.AppendLine(('  <p class="screen-caption">{0} &nbsp;&middot;&nbsp; {1}</p>' -f
        $encode::HtmlEncode($definition.Form), $encode::HtmlEncode($definition.Title)))

    [void]$sb.AppendLine('  <div class="frame">')

    # Sidebar navigation
    [void]$sb.AppendLine('    <div class="sidebar">')
    [void]$sb.AppendLine(('      <div class="brand">{0}<small>Technical knowledge</small></div>' -f $encode::HtmlEncode($AppTitle)))
    foreach ($candidate in $AllScreens) {
        $cssClass = if ($candidate.Definition.Key -eq $definition.Key) { 'nav-item active' } else { 'nav-item' }
        [void]$sb.AppendLine(('      <div class="{0}">{1}</div>' -f $cssClass, $encode::HtmlEncode($candidate.Definition.NavLabel)))
    }
    [void]$sb.AppendLine('    </div>')

    # Header and content
    [void]$sb.AppendLine('    <div class="main">')
    [void]$sb.AppendLine('      <div class="header">')
    [void]$sb.AppendLine(('        <h2>{0}</h2>' -f $encode::HtmlEncode($definition.Title)))
    [void]$sb.AppendLine(('        <div class="form-name">{0}</div>' -f $encode::HtmlEncode($definition.Form)))
    [void]$sb.AppendLine('      </div>')
    [void]$sb.AppendLine('      <div class="content">')
    [void]$sb.AppendLine(('        <p class="blurb">{0}</p>' -f $encode::HtmlEncode($definition.Blurb)))

    foreach ($section in $Screen.Sections) {
        $block = if ($section.Kind -eq 'cards') {
            New-MtkmCardBlock -Section $section
        } else {
            New-MtkmTableBlock -Section $section
        }
        [void]$sb.AppendLine($block)
    }

    [void]$sb.AppendLine('      </div>')
    [void]$sb.AppendLine('    </div>')
    [void]$sb.AppendLine('  </div>')
    [void]$sb.AppendLine('</div>')

    return $sb.ToString()
}

function New-MtkmScreenPreviewHtml {
    <#
    .SYNOPSIS
        Assembles the complete preview document.

    .PARAMETER Screens
        One object per screen: .Definition (from Get-MtkmScreenDefinition) and .Sections
        (results from Get-MtkmScreenSection).

    .PARAMETER DatabasePath
        The ACCDB the rows were read from, printed so the page is traceable to a build.
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][object[]]$Screens,
        [Parameter(Mandatory)][string]$DatabasePath,
        [Parameter(Mandatory)][datetime]$GeneratedAt,
        [Parameter(Mandatory)][string]$AppTitle
    )

    $encode = [System.Net.WebUtility]
    $sb = New-Object System.Text.StringBuilder

    [void]$sb.AppendLine('<!DOCTYPE html>')
    [void]$sb.AppendLine('<html lang="en">')
    [void]$sb.AppendLine('<head>')
    [void]$sb.AppendLine('<meta charset="utf-8">')
    [void]$sb.AppendLine('<meta name="viewport" content="width=device-width, initial-scale=1">')
    [void]$sb.AppendLine(('<title>{0} &mdash; screen preview</title>' -f $encode::HtmlEncode($AppTitle)))
    [void]$sb.AppendLine('<style>')
    [void]$sb.AppendLine((Get-MtkmScreenPreviewCss))
    [void]$sb.AppendLine('</style>')
    [void]$sb.AppendLine('</head>')
    [void]$sb.AppendLine('<body>')

    [void]$sb.AppendLine('<div class="doc-head">')
    [void]$sb.AppendLine(('<h1>{0} &mdash; screen preview</h1>' -f $encode::HtmlEncode($AppTitle)))
    [void]$sb.AppendLine('<p>Eight screens, each showing the rows its own saved QueryDef returns from the built database. ' +
        'The layout, colours and spacing come from the same shared library the Access form generators use ' +
        '(<code>New-MtkmPalette</code>, <code>Get-MtkmLayout</code>), so this is what the interface is specified to look like. ' +
        'Each window is the specified 1366x700; where a screen holds more than fits, its content area scrolls, ' +
        'and printing expands the window so nothing is lost.</p>')
    [void]$sb.AppendLine('<p class="badge-warn"><strong>This is not the running application.</strong> ' +
        'The Access forms do not exist yet: <code>src/forms/</code> is empty and this machine has the Access Runtime, ' +
        'which cannot create forms. Every value below is real data read from the ACCDB; the window around it is a rendering of the specification, not a screenshot.</p>')
    [void]$sb.AppendLine(('<p class="meta">Database: {0}<br>Generated: {1:yyyy-MM-dd HH:mm} &middot; {2} screens</p>' -f
        $encode::HtmlEncode($DatabasePath), $GeneratedAt, $Screens.Count))
    [void]$sb.AppendLine('</div>')

    foreach ($screen in $Screens) {
        [void]$sb.AppendLine((New-MtkmScreenFrame -Screen $screen -AllScreens $Screens -AppTitle $AppTitle))
    }

    [void]$sb.AppendLine('<div class="footer">')
    [void]$sb.AppendLine('<p>Regenerate with <code>.\scripts\Generate-ScreenPreview.ps1</code>. ' +
        'The data is synthetic: every technician, device, document and case in this database is fictional.</p>')
    [void]$sb.AppendLine('</div>')
    [void]$sb.AppendLine('</body>')
    [void]$sb.AppendLine('</html>')

    return $sb.ToString()
}
