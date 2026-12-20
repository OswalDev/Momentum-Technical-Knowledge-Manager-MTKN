$ErrorActionPreference = 'Continue'
$out = New-Object System.Collections.Generic.List[string]
try {
    $access = [Runtime.InteropServices.Marshal]::GetActiveObject('Access.Application')
    foreach ($reference in $access.VBE.ActiveVBProject.References) {
        $out.Add(('{0} | Broken={1} | GUID={2} | Version={3}.{4} | {5}' -f `
            $reference.Name, $reference.IsBroken, $reference.GUID, $reference.Major, $reference.Minor, $reference.FullPath))
    }
} catch {
    $out.Add('ERROR=' + $_.Exception.Message)
}
$out | Set-Content -LiteralPath 'references.tmp.txt' -Encoding UTF8
