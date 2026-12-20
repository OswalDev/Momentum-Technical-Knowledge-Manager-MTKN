Get-Process MSACCESS -ErrorAction SilentlyContinue |
    Select-Object Id, MainWindowTitle, Responding, StartTime |
    Format-List
Get-ChildItem -LiteralPath 'build\20261219-113609-run' -Force |
    Select-Object Name, Length, LastWriteTime |
    Format-Table -AutoSize
