try {
    $access = New-Object -ComObject Access.Application
    Write-Host "ACCESS_OK version=$($access.Version)"
    $access.Quit() | Out-Null
} catch {
    Write-Host "NO_ACCESS: $($_.Exception.Message)"
}
try {
    $dao = New-Object -ComObject DAO.DBEngine.120
    Write-Host "DAO120_OK version=$($dao.Version)"
} catch {
    Write-Host "NO_DAO: $($_.Exception.Message)"
}
