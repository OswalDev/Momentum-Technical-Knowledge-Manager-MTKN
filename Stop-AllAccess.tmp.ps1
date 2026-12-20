Get-Process MSACCESS -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 2
$remaining = @(Get-Process MSACCESS -ErrorAction SilentlyContinue)
Write-Host ("Access processes remaining: " + $remaining.Count)
Get-ChildItem -Path build -Filter *.laccdb -Recurse -ErrorAction SilentlyContinue | Remove-Item -Force -ErrorAction SilentlyContinue
Write-Host 'Cleared ACCDB lock files.'
