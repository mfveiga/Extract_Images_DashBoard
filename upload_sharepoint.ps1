param(
    [Parameter(Mandatory=$true)]
    [ValidateSet("add", "list", "delete", "update", "sync")]
    [string]$Action,

    [string]$SiteUrl = "https://horsepowertrain.sharepoint.com/sites/CustomerPerformanceM9LATAMGOM",
    [string]$ListName = "Data Dashboard",
    [string]$SourceDir = "Dash_images",
    [string]$InputDir = "snipped_output",
    [int]$ItemId = 0,
    [string]$Filter = "",
    [int]$Interval = 30
)

$ErrorActionPreference = "Stop"
$scriptDir = Split-Path -Parent $MyInvocation.MyCommand.Path

Import-Module PnP.PowerShell -RequiredVersion 1.12.0 -Force

$columnMap = @{
    "CW" = "CW_img"
    "LP" = "LP_img"
    "Title" = "Title_img"
    "dp_lvl_3" = "dp_lvl_3"
    "drv_basic" = "drv_basic"
    "pwt_acl_react" = "pwt_acl_react"
    "cdc_prog" = "cdc_prog"
    "nvh_status" = "nvh_status"
    "pwt_eff" = "pwt_eff"
    "norm_emission" = "norm_emission"
    "test_matrix" = "test_matrix"
}

function Show-Header {
    Clear-Host
    Write-Host "=== SHAREPOINT LIST MANAGER ===" -ForegroundColor Cyan
    Write-Host "Site: $SiteUrl" -ForegroundColor DarkGray
    Write-Host "List: $ListName" -ForegroundColor DarkGray
    Write-Host "Mode: $Action" -ForegroundColor Yellow
}

function Show-Status {
    param([string]$Message, [string]$Type = "INFO")
    $ts = Get-Date -Format "HH:mm:ss"
    switch ($Type) {
        "OK"    { Write-Host "[$ts] [OK]    $Message" -ForegroundColor Green }
        "ERROR" { Write-Host "[$ts] [ERROR] $Message" -ForegroundColor Red }
        "WARN"  { Write-Host "[$ts] [WARN]  $Message" -ForegroundColor Yellow }
        "SYNC"  { Write-Host "[$ts] [SYNC]  $Message" -ForegroundColor Magenta }
        default { Write-Host "[$ts] [INFO]  $Message" -ForegroundColor White }
    }
}

function Show-Dashboard {
    param($Items, $LastSync, $SyncCount, $Errors)
    $cwCount = ($Items | Where-Object { $_["CW"] }).Count
    $lpCount = ($Items | Where-Object { $_["LP"] }).Count
    Write-Host ""
    Write-Host "=== DASHBOARD ===" -ForegroundColor Cyan
    Write-Host "Total Items:  $($Items.Count)" -ForegroundColor White
    Write-Host "With CW:      $cwCount" -ForegroundColor White
    Write-Host "With LP:      $lpCount" -ForegroundColor White
    Write-Host "Last Sync:    $LastSync" -ForegroundColor Yellow
    Write-Host "Syncs:        $SyncCount" -ForegroundColor Yellow
    Write-Host "Errors:       $Errors" -ForegroundColor $(if ($Errors -gt 0) { "Red" } else { "Green" })
}

function Show-ItemList {
    param($Items)
    Write-Host ""
    Write-Host ("SP_ID".PadRight(8) + "Title".PadRight(30) + "Teams".PadRight(10) + "CW".PadRight(10) + "LP") -ForegroundColor Cyan
    Write-Host ("-" * 68) -ForegroundColor Cyan
    foreach ($item in $Items) {
        $spId = $item.Id.ToString().PadRight(8)
        $id = $item["Title"].ToString().PadRight(30).Substring(0,30)
        $teams = $item["Teams"].ToString().PadRight(10).Substring(0,10)
        $cw = $item["CW"].ToString().PadRight(10).Substring(0,10)
        $lp = $item["LP"].ToString()
        Write-Host "$spId$id$teams$cw$lp" -ForegroundColor White
    }
}

function Build-CAMLFilter {
    param([string]$Field, [string]$Value)
    $q = '<View><Query><Where><Contains>'
    $q += '<FieldRef Name=' + [char]39 + $Field + [char]39 + '/>'
    $q += '<Value Type=' + [char]39 + 'Text' + [char]39 + '>' + $Value + '</Value>'
    $q += '</Contains></Where></Query></View>'
    return $q
}

function Parse-Filename {
    param([string]$FileName)
    $m = [regex]::Match($FileName, '^(.+?)_(D&P|E&E|NVH)_(CW\d{4})_(I[A-Z]\d{2})_(.+)\.png$')
    if ($m.Success) {
        return @{
            ParentFolder = $m.Groups[1].Value
            Category = $m.Groups[2].Value
            CW = $m.Groups[3].Value
            LP = $m.Groups[4].Value
            Suffix = $m.Groups[5].Value
        }
    }
    $m2 = [regex]::Match($FileName, '^(.+?)_(CW\d{4})_(I[A-Z]\d{2})_(.+)\.png$')
    if ($m2.Success) {
        return @{
            ParentFolder = $m2.Groups[1].Value
            Category = ""
            CW = $m2.Groups[2].Value
            LP = $m2.Groups[3].Value
            Suffix = $m2.Groups[4].Value
        }
    }
    $m3 = [regex]::Match($FileName, '^(.+?)_(D&P|E&E|NVH)_(CW\d{4})_(.+)\.png$')
    if ($m3.Success) {
        return @{
            ParentFolder = $m3.Groups[1].Value
            Category = $m3.Groups[2].Value
            CW = $m3.Groups[3].Value
            LP = ""
            Suffix = $m3.Groups[4].Value
        }
    }
    $m4 = [regex]::Match($FileName, '^(.+?)_(CW\d{4})_(.+)\.png$')
    if ($m4.Success) {
        return @{
            ParentFolder = $m4.Groups[1].Value
            Category = ""
            CW = $m4.Groups[2].Value
            LP = ""
            Suffix = $m4.Groups[3].Value
        }
    }
    return $null
}

function Upload-Group {
    param($Files, [string]$CW, [string]$LP, [string]$GroupKey, [string]$Category = "")

    $uniqueId = if ($Category) { "${Category}_${CW}_${LP}" } elseif ($LP) { "${CW}_${LP}" } else { $CW }

    $escapedId = $uniqueId -replace '&', '&amp;'
    $camlQuery = "<View><Query><Where><Eq><FieldRef Name='Title'/><Value Type='Text'>$escapedId</Value></Eq></Where></Query></View>"
    $existing = Get-PnPListItem -List $ListName -Query $camlQuery -PageSize 1
    if ($existing) {
        Show-Status ("  Skipped (already exists): " + $uniqueId) "WARN"
        return $existing.Id
    }

    $item = Add-PnPListItem -List $ListName -Values @{
        "Title" = $uniqueId
        "Teams" = $Category
        "CW" = $CW
        "LP" = $LP
    }
    $itemId = $item.Id
    Show-Status ("  Created item #" + $itemId + " ($uniqueId)") "OK"

    $sourcePath = Join-Path $scriptDir $SourceDir
    $sourceFiles = Get-ChildItem -Path $sourcePath -Filter ($Files[0].Directory.Parent.Name + ".*") -Recurse
    if ($sourceFiles.Count -gt 0) {
        Add-PnPListItemAttachment -List $ListName -Identity $itemId -Path $sourceFiles[0].FullName | Out-Null
        Show-Status ("  Source: " + $sourceFiles[0].Name) "OK"
    }

    foreach ($img in $Files) {
        $suffix = (Parse-Filename $img.Name).Suffix
        $colName = $columnMap[$suffix]

        if ($colName) {
            $uniqueName = "item" + $itemId + "-" + $img.Name
            $tempFile = Join-Path $env:TEMP $uniqueName
            Copy-Item -Path $img.FullName -Destination $tempFile -Force
            Set-PnPImageListItemColumn -List $ListName -Identity $itemId -Field $colName -Path $tempFile -UpdateType SystemUpdate | Out-Null
            Remove-Item -Path $tempFile -Force -ErrorAction SilentlyContinue
            Show-Status ("  " + $img.Name + " -> " + $colName) "OK"
            Start-Sleep -Milliseconds 500
        }
        else {
            $uniqueName = "item" + $itemId + "-" + $img.Name
            $tempFile = Join-Path $env:TEMP $uniqueName
            Copy-Item -Path $img.FullName -Destination $tempFile -Force
            Add-PnPListItemAttachment -List $ListName -Identity $itemId -Path $tempFile | Out-Null
            Remove-Item -Path $tempFile -Force -ErrorAction SilentlyContinue
            Show-Status ("  " + $img.Name + " -> Attachment") "OK"
            Start-Sleep -Milliseconds 500
        }
    }

    return $itemId
}

Connect-PnPOnline -Url $SiteUrl -UseWebLogin
Show-Status "Connected to SharePoint" "OK"

switch ($Action) {
    "add" {
        Show-Header
        Write-Host "`n--- ADD ITEMS ---" -ForegroundColor Yellow

        $inputPath = Join-Path $scriptDir $InputDir
        if (-not (Test-Path $inputPath)) {
            Show-Status "Input directory not found: $inputPath" "ERROR"
            exit 1
        }

        $pngFiles = Get-ChildItem -Path $inputPath -Filter "*.png"
        if ($pngFiles.Count -eq 0) {
            Show-Status "No PNG files found in $inputPath" "ERROR"
            exit 1
        }

        Show-Status ("Found " + $pngFiles.Count + " PNG files") "OK"

        $groups = @{}
        foreach ($f in $pngFiles) {
            $parsed = Parse-Filename $f.Name
            if ($parsed) {
                $key = $parsed.ParentFolder + "|" + $parsed.CW + "|" + $parsed.LP
                if (-not $groups.ContainsKey($key)) {
                    $groups[$key] = @{ CW = $parsed.CW; LP = $parsed.LP; Category = $parsed.Category; Files = @() }
                }
                if ($parsed.Category -and -not $groups[$key].Category) {
                    $groups[$key].Category = $parsed.Category
                }
                $groups[$key].Files += $f
            }
        }

        Show-Status ("Grouped into " + $groups.Count + " slide(s)") "OK"

        $success = 0
        $errors = 0

        foreach ($key in $groups.Keys) {
            $g = $groups[$key]
            $label = if ($g.Category) { $g.Category } elseif ($g.LP) { $g.CW + " | " + $g.LP } else { $g.CW }
            Show-Status ("Processing: " + $label + " (" + $g.Files.Count + " files)") "SYNC"

            try {
                Upload-Group $g.Files $g.CW $g.LP $key $g.Category | Out-Null
                $success++
            }
            catch {
                Show-Status ("  ERROR: " + $_) "ERROR"
                $errors++
            }
        }

        Show-Status ("=== Done: " + $success + " success, " + $errors + " errors ===") "OK"
        if ($errors -gt 0) { exit 1 }
    }

    "list" {
        Show-Header
        Write-Host "`n--- LIST ITEMS ---" -ForegroundColor Yellow

        $camlQuery = "<View></View>"
        if ($Filter) {
            $camlQuery = Build-CAMLFilter "Title" $Filter
        }

        $items = Get-PnPListItem -List $ListName -Query $camlQuery -PageSize 100
        Show-Status ("Found " + $items.Count + " items") "OK"
        Show-ItemList $items
    }

    "delete" {
        Show-Header
        Write-Host "`n--- DELETE ITEMS ---" -ForegroundColor Yellow

        if ($ItemId -gt 0) {
            Show-Status ("Deleting item #" + $ItemId + "...")
            Remove-PnPListItem -List $ListName -Identity $ItemId -Force
            Show-Status ("Deleted item #" + $ItemId) "OK"
        }
        elseif ($Filter) {
            $camlQuery = Build-CAMLFilter "Title" $Filter
            $items = Get-PnPListItem -List $ListName -Query $camlQuery -PageSize 100

            $deleted = 0
            foreach ($item in $items) {
                Remove-PnPListItem -List $ListName -Identity $item.Id -Force
                Show-Status ("Deleted item #" + $item.Id + ": " + $item["Title"]) "OK"
                $deleted++
            }
            Show-Status ("Deleted " + $deleted + " items") "OK"
        }
        else {
            Show-Status "Specify -ItemId or -Filter to delete" "ERROR"
        }
    }

    "update" {
        Show-Header
        Write-Host "`n--- UPDATE ITEM ---" -ForegroundColor Yellow

        if ($ItemId -le 0) {
            Show-Status "Specify -ItemId to update" "ERROR"
            exit 1
        }

        $existingItem = Get-PnPListItem -List $ListName -Identity $ItemId
        $curUniqueId = $existingItem["Title"]
        $curTeams = $existingItem["Teams"]
        $curCW = $existingItem["CW"]
        $curLP = $existingItem["LP"]
        Show-Status ("Current: UniqueID=" + $curUniqueId + " Teams=" + $curTeams + " CW=" + $curCW + " LP=" + $curLP)

        $inputPath = Join-Path $scriptDir $InputDir
        $pngFiles = Get-ChildItem -Path $inputPath -Filter "*.png"
        $parsed = Parse-Filename $pngFiles[0].Name

        if ($parsed) {
            $cwText = $parsed.CW
            $lpText = $parsed.LP
            $category = $parsed.Category

            $newId = if ($category) { "${category}_${cwText}_${lpText}" } elseif ($lpText) { "${cwText}_${lpText}" } else { $cwText }

            Set-PnPListItem -List $ListName -Identity $ItemId -Values @{
                "Title" = $newId
                "Teams" = $category
                "CW" = $cwText
                "LP" = $lpText
            }

            $oldAttachments = Get-PnPListItemAttachment -List $ListName -Identity $ItemId
            foreach ($att in $oldAttachments) {
                Remove-PnPListItemAttachment -List $ListName -Identity $ItemId -FileName $att.FileName -Force
            }

            foreach ($img in $pngFiles) {
                Add-PnPListItemAttachment -List $ListName -Identity $ItemId -Path $img.FullName
                Show-Status ("  Attached: " + $img.Name) "OK"
            }
        }

        Show-Status ("Updated item #" + $ItemId) "OK"
    }

    "sync" {
        Show-Header
        Write-Host "`n--- AUTO-SYNC MODE ---" -ForegroundColor Yellow
        Write-Host ("Watching: " + $InputDir)
        Write-Host ("Interval: " + $Interval + " seconds")
        Write-Host "Press Ctrl+C to stop"

        $syncCount = 0
        $totalErrors = 0
        $lastSyncTime = "Never"
        $processed = @()

        while ($true) {
            $items = Get-PnPListItem -List $ListName -PageSize 100
            Show-Dashboard $items $lastSyncTime $syncCount $totalErrors

            $inputPath = Join-Path $scriptDir $InputDir
            $files = Get-ChildItem -Path $inputPath -Filter "*.png"
            $newFiles = $files | Where-Object { $processed -notcontains $_.FullName }

            if ($newFiles.Count -gt 0) {
                Show-Status ("Found " + $newFiles.Count + " new file(s)") "SYNC"

                $groups = @{}
                foreach ($f in $newFiles) {
                    $parsed = Parse-Filename $f.Name
                    if ($parsed) {
                        $key = $parsed.ParentFolder + "|" + $parsed.CW + "|" + $parsed.LP
                        if (-not $groups.ContainsKey($key)) {
                            $groups[$key] = @{ CW = $parsed.CW; LP = $parsed.LP; Category = $parsed.Category; Files = @() }
                        }
                        if ($parsed.Category -and -not $groups[$key].Category) {
                            $groups[$key].Category = $parsed.Category
                        }
                        $groups[$key].Files += $f
                    }
                }

                foreach ($key in $groups.Keys) {
                    $g = $groups[$key]
                    $label = if ($g.Category) { $g.Category } elseif ($g.LP) { $g.CW + " | " + $g.LP } else { $g.CW }
                    Show-Status ("Processing: " + $label) "SYNC"

                    try {
                        Upload-Group $g.Files $g.CW $g.LP $key $g.Category | Out-Null
                        $syncCount++
                        $lastSyncTime = Get-Date -Format "HH:mm:ss"
                    }
                    catch {
                        Show-Status ("  ERROR: " + $_) "ERROR"
                        $totalErrors++
                    }
                }

                foreach ($f in $newFiles) {
                    $processed += $f.FullName
                }
            }

            Start-Sleep -Seconds $Interval
        }
    }
}
