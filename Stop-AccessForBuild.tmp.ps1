Get-Process MSACCESS -ErrorAction SilentlyContinue |
    ForEach-Object { $_.CloseMainWindow() | Out-Null }
Start-Sleep -Seconds 3
Get-Process MSACCESS -ErrorAction SilentlyContinue |
    Stop-Process -Force -ErrorAction SilentlyContinue
Remove-Item -LiteralPath 'build\20261219-113609-run\MomentumTechnicalKnowledgeManager.laccdb' -Force -ErrorAction SilentlyContinue
Write-Host 'Access sessions closed.'
