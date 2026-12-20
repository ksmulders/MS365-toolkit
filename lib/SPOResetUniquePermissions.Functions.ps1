# ============================================================
# SPOResetUniquePermissions - remove unique (broken) permissions from
# items in a document library so they inherit from the library again.
#
# Fast path: one REST scan finds only the items that HAVE unique
# permissions; only those are reset, in batches, with throttling retry.
# Fallback (scan not possible): reset every item, like v1.
# ============================================================

$script:ResetDefaultBatchSize = 200

function Write-ResetLog {
    param([System.Collections.IDictionary[]]$Rows)
    Write-AuditLog -Path $script:ResetLogFile -Rows $Rows
}

function New-ResetLogRow {
    param([string]$SiteUrl, [string]$Library, $ItemId, [string]$Path, [string]$Action, [string]$Result, [string]$Message = '')
    return [ordered]@{
        SiteUrl = $SiteUrl
        Library = $Library
        ItemId  = $ItemId
        Path    = $Path
        Action  = $Action
        Result  = $Result
        Message = $Message
    }
}

function Find-UniquePermissionItems {
    # REST: HasUniqueRoleAssignments is selectable, so 5000 items per call instead of one call per item
    param([Parameter(Mandatory)]$Library)

    $found    = [System.Collections.Generic.List[object]]::new()
    $total    = [math]::Max(1, [int]$Library.ItemCount)
    $scanned  = 0
    $activity = T 'Reset_ScanActivity'
    $url      = "/_api/web/lists(guid'$($Library.Id)')/items?`$select=Id,FileRef,HasUniqueRoleAssignments&`$top=5000"

    while ($url) {
        $pageUrl  = $url
        $response = Invoke-WithRetry { Invoke-PnPSPRestMethod -Method Get -Url $pageUrl -ErrorAction Stop }

        foreach ($item in @($response.value)) {
            $scanned++
            if ($item.HasUniqueRoleAssignments) {
                $found.Add([PSCustomObject]@{ Id = [int]$item.Id; Path = [string]$item.FileRef })
            }
        }
        Write-Progress -Activity $activity -Status ('{0} / {1}' -f $scanned, $total) `
            -PercentComplete ([math]::Min(100, [int](100 * $scanned / $total)))

        $url = $response.'odata.nextLink'
        if (-not $url) { $url = $response.'@odata.nextLink' }
    }
    Write-Progress -Activity $activity -Completed
    return , $found
}

function Get-AllItemIds {
    # Fallback: every item in the library (only ID + path are loaded)
    param([Parameter(Mandatory)]$Library)
    $all = [System.Collections.Generic.List[object]]::new()
    Get-PnPListItem -List $Library.Id -PageSize 2000 -Fields 'ID', 'FileRef' -ErrorAction Stop | ForEach-Object {
        $all.Add([PSCustomObject]@{ Id = [int]$_.Id; Path = [string]$_['FileRef'] })
    }
    return , $all
}

function Reset-ItemInheritance {
    param(
        [Parameter(Mandatory)][string]$SiteUrl,
        [Parameter(Mandatory)]$Library,
        [Parameter(Mandatory)][object[]]$Items,
        [int]$BatchSize = $script:ResetDefaultBatchSize
    )

    $ctx      = $Library.Context
    $spList   = $ctx.Web.Lists.GetById([guid]$Library.Id)
    $total    = $Items.Count
    $ok       = 0
    $failed   = 0
    $activity = T 'Reset_Activity' $Library.Title
    $watch    = [System.Diagnostics.Stopwatch]::StartNew()

    for ($i = 0; $i -lt $total; $i += $BatchSize) {
        $last  = [math]::Min($i + $BatchSize, $total) - 1
        $batch = @($Items[$i..$last])
        $rows  = [System.Collections.Generic.List[System.Collections.IDictionary]]::new()

        try {
            # One round trip per batch; on throttling the whole batch is queued again
            Invoke-WithRetry {
                foreach ($it in $batch) { $spList.GetItemById($it.Id).ResetRoleInheritance() }
                $ctx.ExecuteQuery()
            }
            $ok += $batch.Count
            foreach ($it in $batch) { $rows.Add((New-ResetLogRow $SiteUrl $Library.Title $it.Id $it.Path 'ResetInheritance' 'OK')) }
        } catch {
            # One bad item fails the whole batch: retry item by item so the rest still gets done
            Write-Debug "Batch $i-$last failed: $($_.Exception.Message) - retrying per item"
            foreach ($it in $batch) {
                try {
                    Invoke-WithRetry -Retries 3 {
                        $spList.GetItemById($it.Id).ResetRoleInheritance()
                        $ctx.ExecuteQuery()
                    }
                    $ok++
                    $rows.Add((New-ResetLogRow $SiteUrl $Library.Title $it.Id $it.Path 'ResetInheritance' 'OK'))
                } catch {
                    $failed++
                    Write-Fail (T 'Reset_ItemFailed' $it.Path $_.Exception.Message)
                    $rows.Add((New-ResetLogRow $SiteUrl $Library.Title $it.Id $it.Path 'ResetInheritance' 'Fail' $_.Exception.Message))
                }
            }
        }
        Write-ResetLog -Rows $rows

        $done = $last + 1
        $rate = $done / [math]::Max(1, $watch.Elapsed.TotalSeconds)
        $eta  = [int](($total - $done) / [math]::Max(0.01, $rate))
        Write-Progress -Activity $activity -Status (T 'Reset_ProgressStatus' $done $total $failed) `
            -PercentComplete ([int](100 * $done / $total)) -SecondsRemaining $eta
    }
    Write-Progress -Activity $activity -Completed

    return [PSCustomObject]@{ Ok = $ok; Failed = $failed; Minutes = [math]::Round($watch.Elapsed.TotalMinutes, 1) }
}

function Reset-LibraryInheritanceIfWanted {
    # The library itself may also have unique permissions: only reset it on a typed YES
    param([Parameter(Mandatory)][string]$SiteUrl, [Parameter(Mandatory)]$Library)
    try {
        $list = Get-PnPList -Identity $Library.Id -Includes HasUniqueRoleAssignments -ErrorAction Stop
    } catch {
        Write-Debug "HasUniqueRoleAssignments of library not readable: $($_.Exception.Message)"
        return
    }
    if (-not $list.HasUniqueRoleAssignments) { return }

    Write-Warn "`n$(T 'Reset_LibraryUnique' $Library.Title)"
    Write-Warn (T 'Reset_LibraryWarning')
    if (-not (Confirm-Typed (T 'Reset_AskLibrary'))) {
        Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $Library.Title '' '' 'ResetLibraryInheritance' 'Skip' 'Not confirmed')
        return
    }
    try {
        $list.ResetRoleInheritance()
        $list.Context.ExecuteQuery()
        Write-Ok (T 'Reset_LibraryDone')
        Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $Library.Title '' '' 'ResetLibraryInheritance' 'OK')
    } catch {
        Write-Fail (T 'Reset_LibraryFail' $_.Exception.Message)
        Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $Library.Title '' '' 'ResetLibraryInheritance' 'Fail' $_.Exception.Message)
    }
}

function Invoke-LibraryPermissionReset {
    param([Parameter(Mandatory)][string]$SiteUrl, [Parameter(Mandatory)]$Library)

    $batchSize = if ([int]$script:Opt.BatchSize -gt 0) { [int]$script:Opt.BatchSize } else { $script:ResetDefaultBatchSize }
    $title     = [string]$Library.Title

    Write-Info "`n$(T 'Reset_Scanning' $title $Library.ItemCount)"
    $items = $null
    try {
        $items = Find-UniquePermissionItems -Library $Library
    } catch {
        Write-Warn (T 'Reset_ScanFailed' $_.Exception.Message)
    }

    if ($null -eq $items) {
        # Fallback: same behaviour as v1 (every item), after an explicit YES
        if (-not (Confirm-Typed (T 'Reset_FallbackConfirm' $Library.ItemCount))) {
            Write-Muted (T 'Cancelled')
            Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $title '' '' 'ResetAll' 'Cancel' 'User cancelled')
            return
        }
        Write-Info (T 'Reset_Collecting')
        $items = Get-AllItemIds -Library $Library
    } else {
        Write-Info (T 'Reset_Found' $items.Count $Library.ItemCount)
        if ($items.Count -eq 0) {
            Write-Ok (T 'Reset_NothingToDo')
            Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $title '' '' 'Scan' 'OK' 'No items with unique permissions')
        } else {
            # Keep a record of what had unique permissions before they are gone
            $export = New-OutputPath -Prefix "SPO_UniquePermissions_$title"
            $items | Select-Object Id, Path | Export-Csv -Path $export -NoTypeInformation -Encoding UTF8
            Write-Muted (T 'Reset_ExportList' $export)

            if (-not (Confirm-Typed (T 'Reset_Confirm' $items.Count))) {
                Write-Muted (T 'Cancelled')
                Write-ResetLog -Rows (New-ResetLogRow $SiteUrl $title '' '' 'ResetInheritance' 'Cancel' 'User cancelled')
                $items = $null
            }
        }
    }

    if ($items -and $items.Count -gt 0) {
        $r = Reset-ItemInheritance -SiteUrl $SiteUrl -Library $Library -Items @($items) -BatchSize $batchSize
        Write-Host ''
        Write-BoxTop -Left (T 'Reset_SummaryHeader')
        Write-BoxLine @(@{ Text = (T 'Reset_SummaryOk' $r.Ok); Color = $script:UiColor.Ok })
        Write-BoxLine @(@{ Text = (T 'Reset_SummaryFailed' $r.Failed); Color = $(if ($r.Failed -gt 0) { $script:UiColor.Warn } else { $script:UiColor.Text }) })
        Write-BoxLine @(T 'Reset_SummaryTime' $r.Minutes)
        Write-BoxBottom
    }

    Reset-LibraryInheritanceIfWanted -SiteUrl $SiteUrl -Library $Library
}

function Start-SPOResetUniquePermissions {
    Clear-UiScreen
    Show-Header (T 'Reset_Title') -Context @(, @((T 'Ui_Account'), $script:AdminUser))

    if (-not (Initialize-RequiredModule -Name 'PnP.PowerShell')) { return }
    if (-not $script:ResetLogFile) { $script:ResetLogFile = New-OutputPath -Prefix 'SPO_ResetPermissions_Audit' -Audit }

    do {
        $site = Select-SpoSite
        if ($site -and (Connect-Spo -Url $site)) {
            $library = Select-SpoLibrary
            if ($library) { Invoke-LibraryPermissionReset -SiteUrl $site -Library $library }
        }
    } while (Test-Yes (Read-Answer (T 'Spo_AskAnotherSite')) -DefaultNo)
}
