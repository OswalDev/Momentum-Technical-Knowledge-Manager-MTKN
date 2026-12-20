@(
    'C:\Program Files\Microsoft Office\root\Office16\ACEDAO.DLL',
    'C:\Program Files\Common Files\Microsoft Shared\Office16\ACEDAO.DLL'
) | ForEach-Object {
    [pscustomobject]@{
        Path   = $_
        Exists = Test-Path -LiteralPath $_
    }
} | Format-Table -AutoSize
