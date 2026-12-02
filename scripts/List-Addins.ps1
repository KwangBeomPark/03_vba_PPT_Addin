$ppt = New-Object -ComObject PowerPoint.Application
Write-Host "Total AddIns count: $($ppt.AddIns.Count)"
for ($i = 1; $i -le $ppt.AddIns.Count; $i++) {
    try {
        $a = $ppt.AddIns.Item($i)
        Write-Host "[$i] Name: $($a.Name)"
        Write-Host "    FullName:   $($a.FullName)"
        Write-Host "    Path:       $($a.Path)"
        Write-Host "    Loaded:     $($a.Loaded)"
        Write-Host "    Registered: $($a.Registered)"
    } catch {
        Write-Host "[$i] Error reading addin: $($_.Exception.Message)"
    }
}
$ppt.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
