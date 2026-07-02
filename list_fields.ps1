Connect-PnPOnline -Url "https://horsepowertrain.sharepoint.com/sites/CustomerPerformanceM9LATAMGOM" -UseWebLogin
$fields = Get-PnPField -List "Data Dashboard" | Where-Object { $_.Hidden -eq $false } | Select-Object Title, InternalName, TypeAsString | Sort-Object Title
$fields | Format-Table -AutoSize
Disconnect-PnPOnline
