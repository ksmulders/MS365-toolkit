# ============================================================
# SPOHomeManager - set the homepage of a SharePoint Online site.
# Candidates are detected dynamically: modern pages + document libraries.
# ============================================================

function Write-HomeLog {
    param([string]$SiteUrl, [string]$OldHome, [string]$NewHome, [string]$Action, [string]$Result, [string]$Message = '')
    Write-AuditLog -Path $script:HomeLogFile -Rows ([ordered]@{
        SiteUrl  = $SiteUrl
        OldHome  = $OldHome
        NewHome  = $NewHome
        Action   = $Action
        Result   = $Result
        Message  = $Message
    })
}

function Get-HomepageCandidates {
    param([string]$WebRoot = '/')

    $result = [System.Collections.Generic.List[object]]::new()
    try {
        # One call for all lists; 119 = Site Pages, 101 = document library (language independent)
        $lists = @(Get-PnPList -Includes RootFolder, DefaultViewUrl -ErrorAction Stop |
            Where-Object { -not $_.Hidden -and $_.BaseTemplate -in @(101, 119) })
    } catch {
        Write-Muted (T 'Home_ListsFail' $_.Exception.Message)
        return , $result
    }

    # Modern pages first: that is what a homepage usually is
    foreach ($pageList in ($lists | Where-Object BaseTemplate -eq 119)) {
        $root = Get-WebRelativePath $pageList.RootFolder.ServerRelativeUrl $WebRoot
        try {
            Get-PnPListItem -List $pageList.Id -PageSize 500 -Fields 'FileLeafRef' -ErrorAction Stop | ForEach-Object {
                $leaf = [string]$_['FileLeafRef']
                if ($leaf -like '*.aspx') {
                    $result.Add([PSCustomObject]@{ Display = "[$($pageList.Title)] $leaf"; RelUrl = "$root/$leaf" })
                }
            }
        } catch {
            Write-Debug "Pages of '$($pageList.Title)' skipped: $($_.Exception.Message)"
        }
    }

    # Document libraries -> their default view
    foreach ($lib in ($lists | Where-Object BaseTemplate -eq 101 | Sort-Object Title)) {
        $view = if ($lib.DefaultViewUrl) {
            Get-WebRelativePath $lib.DefaultViewUrl $WebRoot
        } else {
            (Get-WebRelativePath $lib.RootFolder.ServerRelativeUrl $WebRoot) + '/Forms/AllItems.aspx'
        }
        $result.Add([PSCustomObject]@{ Display = "[$(T 'Home_Library')] $($lib.Title)"; RelUrl = $view })
    }

    # De-duplicate on RelUrl, keep order
    $seen  = [System.Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $final = [System.Collections.Generic.List[object]]::new()
    foreach ($c in $result) { if ($seen.Add($c.RelUrl)) { $final.Add($c) } }
    return , $final
}

function ConvertTo-HomepageRelUrl {
    # Accepts a relative URL, a server-relative URL or a full URL
    param([string]$Value, [string]$WebRoot)
    $v = "$Value".Trim()
    if ($v -match '^https?://') {
        try { $v = [uri]::UnescapeDataString(([uri]$v).AbsolutePath) } catch {}
    }
    return (Get-WebRelativePath $v $WebRoot)
}

function Select-HomepageTarget {
    param($Candidates, [string]$Current, [string]$WebRoot)

    Write-Section (T 'Home_Header')
    $shown  = @($Candidates | Select-Object -First 200)
    $digits    = ([string]$shown.Count).Length
    $textWidth = ($shown | ForEach-Object { ([string]$_.Display).Length } | Measure-Object -Maximum).Maximum
    for ($i = 0; $i -lt $shown.Count; $i++) {
        $isCurrent = [bool]($Current -and $shown[$i].RelUrl -eq $Current)
        $detail    = $shown[$i].RelUrl + $(if ($isCurrent) { "  $(T 'Home_CurrentMark')" } else { '' })
        Write-PickItem ($i + 1) $shown[$i].Display $detail -Digits $digits -TextWidth $textWidth -Current:$isCurrent
    }
    Write-PickItem 0 (T 'Home_CustomOption') -Digits $digits

    $answer = Read-Answer (T 'Spo_PickNumber')
    if ($answer -eq '0') {
        $custom = Read-Answer (T 'Home_AskCustom')
        if (-not $custom) { return $null }
        return (ConvertTo-HomepageRelUrl $custom $WebRoot)
    }
    $n = 0
    if ([int]::TryParse($answer, [ref]$n) -and $n -ge 1 -and $n -le $shown.Count) { return $shown[$n - 1].RelUrl }
    return $null
}

function Invoke-HomepageChange {
    param([Parameter(Mandatory)][string]$SiteUrl)

    if (-not (Connect-Spo -Url $SiteUrl)) {
        Write-HomeLog $SiteUrl '' '' 'Connect' 'Fail' 'Connect failed'
        return
    }

    $webRoot = '/'
    try { $webRoot = (Get-PnPWeb -Includes ServerRelativeUrl -ErrorAction Stop).ServerRelativeUrl } catch {}
    $current = $null
    try { $current = [string](Get-PnPHomePage -ErrorAction Stop) } catch {}
    $currentText = if ($current) { $current } else { '?' }
    Write-Info (T 'Home_Current' $currentText)

    $target = Select-HomepageTarget -Candidates (Get-HomepageCandidates -WebRoot $webRoot) -Current $current -WebRoot $webRoot
    if (-not $target) {
        Write-Muted (T 'Home_NoTarget')
        Write-HomeLog $SiteUrl $current '' 'SelectHomePage' 'Cancel' 'No selection'
        return
    }
    if ($current -and $target -eq $current) {
        Write-Muted (T 'Home_AlreadySet')
        Write-HomeLog $SiteUrl $current $target 'Set-PnPHomePage' 'Skip' 'Already the homepage'
        return
    }

    Write-Section (T 'Home_PreviewHeader')
    Write-Muted (T 'Home_PreviewSite' $SiteUrl)
    Write-Muted (T 'Home_PreviewOld' $currentText)
    Write-Note  (T 'Home_PreviewNew' $target)

    if (-not (Confirm-Typed (T 'Home_Confirm'))) {
        Write-Muted (T 'Cancelled')
        Write-HomeLog $SiteUrl $current $target 'Set-PnPHomePage' 'Cancel' 'User cancelled'
        return
    }

    try {
        Set-PnPHomePage -RootFolderRelativeUrl $target -ErrorAction Stop
        $after = $target
        try { $after = [string](Get-PnPHomePage -ErrorAction Stop) } catch {}
        Write-Ok (T 'Home_Success' $after)
        Write-HomeLog $SiteUrl $current $target 'Set-PnPHomePage' 'OK' "Now: $after"
    } catch {
        Write-Fail (T 'Home_Failed' $_.Exception.Message)
        Write-HomeLog $SiteUrl $current $target 'Set-PnPHomePage' 'Fail' $_.Exception.Message
    }
}

function Start-SPOHomeManager {
    Clear-UiScreen
    Show-Header (T 'Home_Title') -Context @(, @((T 'Ui_Account'), $script:AdminUser))

    if (-not (Initialize-RequiredModule -Name 'PnP.PowerShell')) { return }
    if (-not $script:HomeLogFile) { $script:HomeLogFile = New-OutputPath -Prefix 'SPO_HomePage_Audit' -Audit }

    do {
        $site = Select-SpoSite
        if ($site) { Invoke-HomepageChange -SiteUrl $site }
    } while (Test-Yes (Read-Answer (T 'Spo_AskAnotherSite')) -DefaultNo)
}
