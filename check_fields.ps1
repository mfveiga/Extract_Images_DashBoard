Import-Module PnP.PowerShell -RequiredVersion 1.12.0 -Force
Connect-PnPOnline -Url 'https://horsepowertrain.sharepoint.com/sites/CustomerPerformanceM9LATAMGOM' -UseWebLogin
$fields = Get-PnPField -List 'Data Dashboard'
foreach ($f in $fields) {
    Write-Host ($f.InternalName + " | " + $f.Title + " | " + $f.TypeAsString)
}
