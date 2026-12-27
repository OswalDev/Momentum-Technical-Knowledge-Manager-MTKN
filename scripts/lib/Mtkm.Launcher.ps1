<#
.SYNOPSIS
    Helpers for driving the compiled launcher (MTKM.exe) from PowerShell.

.DESCRIPTION
    Shared by Build-Launcher.ps1 and Test-Application.ps1 so that "run the
    executable in check mode and read its report" exists once.

    The launcher is a Windows GUI program: it has no console output when started
    normally, and its report is the key=value file --report asks it to write.
    That is what these functions read.

    Dot-sourced by scripts\lib\Mtkm.Common.ps1, so any script that loads the
    common library has it.
#>

function Remove-MtkmFile {
    <#
    .SYNOPSIS
        Deletes a file, retrying briefly when it is momentarily locked.
    .DESCRIPTION
        A report written by a --check run can still be held open for a moment by
        the just-exited process or by antivirus scanning the new file.
        Remove-Item reports that as "Access to the path is denied", which is a
        timing accident rather than a build problem, so retry a few times instead
        of failing on it.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory)][string]$Path)

    if (-not (Test-Path -LiteralPath $Path)) { return }

    for ($attempt = 0; $attempt -lt 6; $attempt++) {
        try {
            Remove-Item -LiteralPath $Path -Force -ErrorAction Stop
            return
        } catch {
            if ($attempt -eq 5) { throw }
            Start-Sleep -Milliseconds 250
        }
    }
}

function Invoke-MtkmLauncherCheck {
    <#
    .SYNOPSIS
        Runs MTKM.exe with --check and returns its exit code and report.
    .DESCRIPTION
        Start-Process -Wait, not the call operator, because the launcher is a
        GUI-subsystem program: its exit code is what matters here and its report
        is the file it writes, not anything on stdout.

    .OUTPUTS
        PSCustomObject with ExitCode (int), Report (raw text) and Values
        (hashtable of the key=value lines).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$Executable,
        [Parameter(Mandatory)][string]$ArgumentLine,
        [Parameter(Mandatory)][string]$ReportPath
    )

    Remove-MtkmFile -Path $ReportPath

    $process = Start-Process -FilePath $Executable -ArgumentList $ArgumentLine -PassThru -Wait
    $reportText = ''
    if (Test-Path -LiteralPath $ReportPath) {
        $reportText = Get-Content -LiteralPath $ReportPath -Raw
    }

    # key=value lines into a hashtable
    $values = @{}
    foreach ($line in ($reportText -split "`r?`n")) {
        $separator = $line.IndexOf('=')
        if ($separator -gt 0) {
            $values[$line.Substring(0, $separator)] = $line.Substring($separator + 1)
        }
    }

    return [pscustomobject]@{
        ExitCode = $process.ExitCode
        Report   = $reportText
        Values   = $values
    }
}
