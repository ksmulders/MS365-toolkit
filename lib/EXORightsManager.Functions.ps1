# ============================================================
# EXORightsManager - Exchange Online mailbox permissions + Send From Alias
# Sign-in uses Microsoft's built-in Exchange Online PowerShell app:
# no app registration, ClientId/AppId or certificate needed.
# ============================================================

$script:ExoMinModuleVersion = [version]'3.10.1'
$script:ExoCacheMinutes     = 10
$script:RecipientCache      = @{}
$script:PermColors          = @{ SendOnBehalf = 'Yellow'; SendAs = 'Cyan'; FullAccess = 'Green' }
$script:PermTitles          = @{ SendAs = 'Send As'; SendOnBehalf = 'Send on Behalf'; FullAccess = 'Full Access' }
$script:PermOrder           = @('SendAs', 'SendOnBehalf', 'FullAccess')

# ===============================
# SIGN-IN
# ===============================
function Get-ExoAdminIdentity {
    try {
        $ctx = Get-ConnectionInformation -ErrorAction Stop |
            Where-Object { $_.State -eq 'Connected' -or -not $_.State } |
            Select-Object -First 1
        if ($ctx -and $ctx.UserPrincipalName) { return [string]$ctx.UserPrincipalName }
    } catch {}
    if ($env:USERNAME -and $env:USERDNSDOMAIN) { return "$env:USERNAME@$env:USERDNSDOMAIN" }
    return [Environment]::UserName
}

function Connect-Exo {
    if ($script:ExoConnected) { return $true }

    $cmd     = Get-Command Connect-ExchangeOnline -ErrorAction Stop
    $hasWam  = $cmd.Parameters.ContainsKey('DisableWAM')
    $methods = Get-LoginMethodOrder -Supported @('Browser', 'NoWAM', 'DeviceCode')

    # A UPN only helps the browser flows (it pre-selects the account)
    $upn = [string]$script:Opt.UserPrincipalName
    if (-not $upn -and @($methods | Where-Object { $_ -ne 'DeviceCode' }).Count -gt 0 -and [Environment]::UserInteractive) {
        $upn = Read-Answer (T 'Exo_AskUpn')
        if ($upn) { $script:Opt.UserPrincipalName = $upn }
    }

    foreach ($method in $methods) {
        if ($method -eq 'NoWAM' -and -not $hasWam) { continue }

        $params = @{ ShowBanner = $false; ErrorAction = 'Stop' }
        switch ($method) {
            'Browser'    { if ($upn) { $params.UserPrincipalName = $upn } }
            'NoWAM'      { $params.DisableWAM = $true; if ($upn) { $params.UserPrincipalName = $upn } }
            'DeviceCode' { $params.Device = $true }
        }

        Write-Info (T "Login_$method")
        Write-Debug ('Connect-ExchangeOnline ' + (($params.Keys | ForEach-Object { "-$_" }) -join ' '))
        try {
            Connect-ExchangeOnline @params
            $script:ExoConnected = $true
            $script:AdminUser    = Get-ExoAdminIdentity
            Write-Ok (T 'Connected' $script:AdminUser)
            return $true
        } catch {
            Write-Fail (T 'LoginFailed' $_.Exception.Message)
        }
    }

    $hint = if ($script:Opt.LoginMethod -eq 'DeviceCode') { '' } else { ' -LoginMethod DeviceCode' }
    Write-Fail ((T 'Exo_LoginGaveUp') + $hint)
    return $false
}

function Write-ExoLog {
    param([string]$Mailbox, [string]$User, [string]$Permission, [string]$Action, [string]$Result, [string]$Message = '')
    Write-AuditLog -Path $script:ExoLogFile -Rows ([ordered]@{
        Mailbox    = $Mailbox
        User       = $User
        Permission = $Permission
        Action     = $Action
        Result     = $Result
        Message    = $Message
    })
}

# ===============================
# RECIPIENT RESOLUTION (cached)
# ===============================
function Resolve-RecipientSmtp {
    param([string]$Identity)

    if ([string]::IsNullOrWhiteSpace($Identity)) { return $null }
    $id  = $Identity.Trim()
    $key = $id.ToLowerInvariant()
    if ($script:RecipientCache.ContainsKey($key)) { return $script:RecipientCache[$key] }

    $smtp = $null
    # Orphaned SIDs (deleted accounts) can never be resolved: skip the lookup
    if ($key -notmatch '^s-1-\d+-') {
        try {
            $smtp = ([string](Get-EXORecipient -Identity $id -ErrorAction Stop).PrimarySmtpAddress).ToLowerInvariant()
        } catch {
            try {
                $smtp = ([string](Get-Recipient -Identity $id -ErrorAction Stop).PrimarySmtpAddress).ToLowerInvariant()
            } catch {
                Write-Debug "Resolve-RecipientSmtp: '$id' not found"
            }
        }
    }
    if ([string]::IsNullOrWhiteSpace($smtp)) { $smtp = $null }
    $script:RecipientCache[$key] = $smtp
    return $smtp
}

function Split-UserInput {
    param([string]$Raw)
    if (-not $Raw) { return @() }
    return @($Raw.Split(',') | ForEach-Object { $_.Trim() } | Where-Object { $_ })
}

# ===============================
# READ PERMISSIONS
# ===============================
function Get-MailboxObject {
    param([Parameter(Mandatory)][string]$Identity)
    try {
        return Get-EXOMailbox -Identity $Identity.Trim() -ErrorAction Stop -Properties GrantSendOnBehalfTo, DisplayName,
            MessageCopyForSentAsEnabled, MessageCopyForSendOnBehalfEnabled,
            ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward, HiddenFromAddressListsEnabled
    } catch {
        return $null
    }
}

function New-RightEntry {
    param([string]$Mailbox, [string]$RawIdentity, [string]$Permission)
    $smtp = Resolve-RecipientSmtp $RawIdentity
    [PSCustomObject]@{
        Mailbox     = $Mailbox
        User        = if ($smtp) { $smtp } else { $RawIdentity.ToLowerInvariant() }
        Permission  = $Permission
        Resolved    = [bool]$smtp
        RawIdentity = $RawIdentity
    }
}

function Test-HasAccessRight {
    param($AccessRights, [string]$Right)
    return ((@($AccessRights) -join ',') -split '\s*,\s*') -contains $Right
}

function Get-MailboxRights {
    param([Parameter(Mandatory)]$MailboxObject)

    $mbx  = ([string]$MailboxObject.PrimarySmtpAddress).ToLowerInvariant()
    $list = [System.Collections.Generic.List[object]]::new()
    Write-Debug "Get-MailboxRights: $mbx"

    foreach ($u in @($MailboxObject.GrantSendOnBehalfTo)) {
        if ($u) { $list.Add((New-RightEntry $mbx ([string]$u) 'SendOnBehalf')) }
    }

    # -AccessRights filters server-side; the Where-Object keeps it safe on older module versions
    Get-EXORecipientPermission -Identity $mbx -AccessRights SendAs -ResultSize Unlimited -ErrorAction SilentlyContinue |
        Where-Object {
            (Test-HasAccessRight $_.AccessRights 'SendAs') -and
            -not $_.IsInherited -and
            [string]$_.Trustee -notlike 'NT AUTHORITY\SELF'
        } |
        ForEach-Object { $list.Add((New-RightEntry $mbx ([string]$_.Trustee) 'SendAs')) }

    Get-EXOMailboxPermission -Identity $mbx -ResultSize Unlimited -ErrorAction SilentlyContinue |
        Where-Object {
            (Test-HasAccessRight $_.AccessRights 'FullAccess') -and
            -not $_.IsInherited -and
            [string]$_.User -notlike 'NT AUTHORITY\SELF'
        } |
        ForEach-Object { $list.Add((New-RightEntry $mbx ([string]$_.User) 'FullAccess')) }

    return , $list
}

function Get-TenantRights {
    # Reading every mailbox is slow: reuse the result for a few minutes (cleared after every change).
    # -Refresh always reads fresh data (used before bulk removals).
    param([switch]$Refresh)
    $cache = $script:TenantRightsCache
    if (-not $Refresh -and $cache -and ((Get-Date) - $cache.Time).TotalMinutes -lt $script:ExoCacheMinutes) {
        Write-Muted (T 'Exo_UsingCache' ([int]((Get-Date) - $cache.Time).TotalMinutes))
        return , $cache.Data
    }

    Write-Info "`n$(T 'Exo_Fetching')"
    $all       = [System.Collections.Generic.List[object]]::new()
    $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -Properties GrantSendOnBehalfTo)
    $i = 0
    foreach ($m in $mailboxes) {
        $i++
        Write-Progress -Activity (T 'Exo_Progress') -Status "$i / $($mailboxes.Count): $($m.PrimarySmtpAddress)" `
            -PercentComplete ([int](($i / [math]::Max(1, $mailboxes.Count)) * 100))
        foreach ($entry in (Get-MailboxRights -MailboxObject $m)) { $all.Add($entry) }
    }
    Write-Progress -Activity (T 'Exo_Progress') -Completed

    $script:TenantRightsCache = @{ Time = Get-Date; Data = $all }
    return , $all
}

# ===============================
# DISPLAY
# ===============================
function Write-PermLine {
    # "    • Send As          text" in the permission's own colour
    param([string]$Permission, [string]$Text)
    Write-Host '    ' -NoNewline
    Write-Host "$($script:Glyph.Note) " -ForegroundColor $script:PermColors[$Permission] -NoNewline
    Write-Host ($script:PermTitles[$Permission].PadRight(17)) -ForegroundColor $script:PermColors[$Permission] -NoNewline
    Write-Host $Text
}

function Show-Rights {
    # Panel with the current permissions, grouped per type:
    # ╭─ info@contoso.com ─────────── 3 permissions ─╮
    # │ Send As          piet@contoso.com            │
    # │ Send on Behalf   —                           │
    # │ Full Access      piet@contoso.com            │
    # │                  s-1-5-21-... (deleted)      │
    # ╰──────────────────────────────────────────────╯
    param([string]$Mailbox, $Rights)

    $w     = Get-UiWidth
    $count = @($Rights).Count
    Write-Host ''
    Write-BoxTop -Left $Mailbox -Right (T 'Exo_PermCount' $count) -Width $w
    foreach ($perm in $script:PermOrder) {
        $color = $script:PermColors[$perm]
        $label = $script:PermTitles[$perm].PadRight(17)
        $items = @($Rights | Where-Object Permission -eq $perm | Sort-Object User)
        if ($items.Count -eq 0) {
            Write-BoxLine -Width $w -Segments @(@{ Text = $label; Color = $color }, @{ Text = $script:Glyph.Dash; Color = $script:UiColor.Muted })
            continue
        }
        for ($i = 0; $i -lt $items.Count; $i++) {
            $first = if ($i -eq 0) { @{ Text = $label; Color = $color } } else { ' ' * $label.Length }
            $segs  = @($first, @{ Text = $items[$i].User; Color = $script:UiColor.Text })
            if (-not $items[$i].Resolved) { $segs += @{ Text = " $(T 'Exo_UnresolvedShort')"; Color = $script:UiColor.Muted } }
            Write-BoxLine -Width $w -Segments $segs
        }
    }
    Write-BoxBottom -Width $w
}

function Show-UserRightsOnMailbox {
    param([string]$Mailbox, $Rights)

    $raw      = Read-Answer (T 'Exo_AskUser')
    $userSmtp = Resolve-RecipientSmtp $raw
    if (-not $userSmtp) {
        Write-Fail (T 'Exo_UserNotFound' $raw)
        return
    }
    Write-Section (T 'Exo_PermsFor' $Mailbox $userSmtp)
    $hits = @($Rights | Where-Object User -eq $userSmtp)
    if ($hits.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }
    foreach ($h in $hits) { Write-PermLine -Permission $h.Permission }
}

# ===============================
# TENANT-WIDE TOOLS
# ===============================
function Export-AllRights {
    $report = Get-TenantRights
    $path   = New-OutputPath -Prefix 'Exchange_Full_Rights_Report'
    $report | Select-Object Mailbox, User, Permission, Resolved, RawIdentity |
        Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-Ok "`n$(T 'Exo_ExportDone')"
    Write-Muted $path
}

function Search-UserTenantRights {
    $raw  = Read-Answer (T 'Exo_AskUserTenant')
    $smtp = Resolve-RecipientSmtp $raw
    if (-not $smtp) {
        Write-Fail (T 'Exo_UserNotFound' $raw)
        return
    }
    Write-Info "`n$(T 'Exo_Searching' $smtp)"

    $found = @((Get-TenantRights) | Where-Object User -eq $smtp)
    if ($found.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }
    Write-Section (T 'Exo_PermsFound')
    $width = [math]::Max(10, ($found | ForEach-Object { $_.Mailbox.Length } | Measure-Object -Maximum).Maximum)
    foreach ($f in ($found | Sort-Object Mailbox, Permission)) {
        Write-PermLine -Permission $f.Permission -Text $f.Mailbox
    }
}

# ===============================
# ORG CONFIG: SEND FROM ALIAS
# ===============================
function Get-SendFromAliasStatus {
    try { return [bool](Get-OrganizationConfig -ErrorAction Stop).SendFromAliasEnabled } catch { return $null }
}

function Switch-SendFromAlias {
    $script:SendFromAliasState = $null   # re-read for the menu afterwards
    Write-Section (T 'Exo_OrgHeader')
    $current = Get-SendFromAliasStatus
    if ($null -eq $current) {
        Write-Fail (T 'Exo_OrgReadFail')
        Write-ExoLog '-' '-' 'OrgConfig' 'ToggleSendFromAlias' 'Fail' 'Unable to read current status'
        return
    }
    Write-Info (T 'Exo_OrgCurrent' $current)

    $target     = -not $current
    $targetText = if ($target) { T 'Exo_Enable' } else { T 'Exo_Disable' }

    if (-not (Confirm-Typed (T 'Exo_OrgConfirm' $targetText))) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog '-' '-' 'OrgConfig' 'ToggleSendFromAlias' 'Cancel' 'User cancelled'
        return
    }

    try {
        Set-OrganizationConfig -SendFromAliasEnabled $target -ErrorAction Stop
        $after = Get-SendFromAliasStatus
        if ($after -eq $target) {
            Write-Ok (T 'Exo_OrgSuccess' $after)
            Write-ExoLog '-' '-' 'OrgConfig' "SetSendFromAlias=$target" 'OK' 'Changed'
        } else {
            Write-Warn (T 'Exo_OrgUnverified')
            Write-ExoLog '-' '-' 'OrgConfig' "SetSendFromAlias=$target" 'Warn' 'Executed, verification uncertain'
        }
    } catch {
        Write-Fail (T 'Exo_OrgError' $_.Exception.Message)
        Write-ExoLog '-' '-' 'OrgConfig' "SetSendFromAlias=$target" 'Fail' $_.Exception.Message
    }
}

# ===============================
# CHANGE PERMISSIONS
# ===============================
function Invoke-AddRightEntry {
    # Grants one permission (no questions asked). Returns 'OK', 'Skip' or 'Fail'.
    # -Existing: the mailbox's current permissions, to skip what is already there.
    param(
        [Parameter(Mandatory)][string]$Mailbox,
        [Parameter(Mandatory)][string]$UserSmtp,
        [Parameter(Mandatory)][ValidateSet('SendAs', 'SendOnBehalf', 'FullAccess')][string]$Permission,
        $Existing,
        [bool]$AutoMapping = $true
    )

    if (@($Existing | Where-Object { $_.User -eq $UserSmtp -and $_.Permission -eq $Permission }).Count -gt 0) {
        Write-Muted (T 'Exo_AlreadyExistsOn' $script:PermTitles[$Permission] $UserSmtp $Mailbox)
        Write-ExoLog $Mailbox $UserSmtp $Permission 'Add' 'Skip' 'Already exists'
        return 'Skip'
    }
    try {
        switch ($Permission) {
            'SendOnBehalf' {
                Set-Mailbox -Identity $Mailbox -GrantSendOnBehalfTo @{ Add = $UserSmtp } -ErrorAction Stop
            }
            'SendAs' {
                Add-RecipientPermission -Identity $Mailbox -Trustee $UserSmtp -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
            }
            'FullAccess' {
                Add-MailboxPermission -Identity $Mailbox -User $UserSmtp -AccessRights FullAccess -InheritanceType All `
                    -AutoMapping $AutoMapping -Confirm:$false -ErrorAction Stop | Out-Null
            }
        }
        $script:TenantRightsCache = $null
        Write-Ok (T 'Exo_AddedOn' $script:PermTitles[$Permission] $UserSmtp $Mailbox)
        $msg = if ($Permission -eq 'FullAccess') { "AutoMapping=$AutoMapping" } else { '' }
        Write-ExoLog $Mailbox $UserSmtp $Permission 'Add' 'OK' $msg
        return 'OK'
    } catch {
        Write-Fail (T 'Exo_AddError' $Permission $UserSmtp $_.Exception.Message)
        Write-ExoLog $Mailbox $UserSmtp $Permission 'Add' 'Fail' $_.Exception.Message
        return 'Fail'
    }
}

function Add-Right {
    param([string]$Mailbox, $Rights, [ValidateSet('SendAs', 'SendOnBehalf', 'FullAccess')][string]$Permission)

    $users = Split-UserInput (Read-Answer (T 'Exo_AskUsers'))
    if ($users.Count -eq 0) { return }

    $autoMapping = $true
    if ($Permission -eq 'FullAccess') { $autoMapping = Test-Yes (Read-Answer (T 'Exo_AskAutoMapping')) }

    foreach ($u in $users) {
        $userSmtp = Resolve-RecipientSmtp $u
        if (-not $userSmtp) {
            Write-Fail (T 'Exo_UserNotFound' $u)
            Write-ExoLog $Mailbox $u $Permission 'Add' 'Fail' 'Recipient not found'
            continue
        }
        [void](Invoke-AddRightEntry -Mailbox $Mailbox -UserSmtp $userSmtp -Permission $Permission `
            -Existing $Rights -AutoMapping $autoMapping)
    }
}

function Invoke-RemoveRightEntry {
    # Removes one permission entry (no questions asked). Returns $true on success.
    param([Parameter(Mandatory)]$Entry)

    $label  = $Entry.User
    $target = if ($Entry.Resolved) { $Entry.User } else { $Entry.RawIdentity }
    try {
        switch ($Entry.Permission) {
            'SendOnBehalf' {
                Set-Mailbox -Identity $Entry.Mailbox -GrantSendOnBehalfTo @{ Remove = $target } -ErrorAction Stop
            }
            'SendAs' {
                Remove-RecipientPermission -Identity $Entry.Mailbox -Trustee $target -AccessRights SendAs -Confirm:$false -ErrorAction Stop
            }
            'FullAccess' {
                Remove-MailboxPermission -Identity $Entry.Mailbox -User $target -AccessRights FullAccess -InheritanceType All -Confirm:$false -ErrorAction Stop
            }
        }
        $script:TenantRightsCache = $null
        Write-Ok (T 'Exo_RemovedOn' $script:PermTitles[$Entry.Permission] $label $Entry.Mailbox)
        Write-ExoLog $Entry.Mailbox $label $Entry.Permission 'Remove' 'OK' ''
        return $true
    } catch {
        Write-Fail (T 'Exo_RemoveError' $Entry.Permission $label $_.Exception.Message)
        Write-ExoLog $Entry.Mailbox $label $Entry.Permission 'Remove' 'Fail' $_.Exception.Message
        return $false
    }
}

function Remove-Right {
    param([string]$Mailbox, $Rights, [ValidateSet('SendAs', 'SendOnBehalf', 'FullAccess')][string]$Permission)

    $permEntries = @($Rights | Where-Object Permission -eq $Permission)
    foreach ($u in (Split-UserInput (Read-Answer (T 'Exo_AskUsers')))) {
        $userSmtp = Resolve-RecipientSmtp $u

        # Match on resolved SMTP; otherwise allow the raw identity (e.g. a deleted account's SID)
        $entry = if ($userSmtp) {
            $permEntries | Where-Object User -eq $userSmtp | Select-Object -First 1
        } else {
            $permEntries | Where-Object { $_.RawIdentity -eq $u -or $_.User -eq $u.ToLowerInvariant() } | Select-Object -First 1
        }
        $label = if ($userSmtp) { $userSmtp } else { $u }

        if (-not $entry) {
            Write-Muted (T 'Exo_NotPresent' $Permission $label)
            Write-ExoLog $Mailbox $label $Permission 'Remove' 'Skip' 'Not present'
            continue
        }

        if (-not (Confirm-Typed (T 'Exo_ConfirmRemove' $Permission $label))) {
            Write-Muted (T 'Cancelled')
            Write-ExoLog $Mailbox $label $Permission 'Remove' 'Cancel' 'User cancelled'
            continue
        }

        [void](Invoke-RemoveRightEntry -Entry $entry)
    }
}

# ===============================
# BULK REMOVAL
# ===============================
function Show-RightEntries {
    # "    • Send As          <mailbox>"  (-ShowUser: the user instead of the mailbox)
    param([Parameter(Mandatory)]$Entries, [switch]$ShowUser)
    foreach ($e in $Entries) {
        $suffix = if ($e.Resolved) { '' } else { " $(T 'Exo_Unresolved')" }
        $text   = if ($ShowUser) { "$($e.User)$suffix" } else { $e.Mailbox }
        Write-PermLine -Permission $e.Permission -Text $text
    }
}

function Invoke-BulkRemoval {
    # Shared flow: show -> save backup CSV -> typed confirmation -> remove -> summary
    param(
        [Parameter(Mandatory)]$Entries,
        [Parameter(Mandatory)][string]$BackupPrefix,
        [Parameter(Mandatory)][string]$ConfirmText,
        [Parameter(Mandatory)][string]$LogLabel
    )

    $Entries = @($Entries | Sort-Object Mailbox, Permission, User)
    if ($Entries.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }

    if (-not (Confirm-Typed $ConfirmText)) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog '-' $LogLabel 'All' 'BulkRemove' 'Cancel' 'User cancelled'
        return
    }

    # Record of what is about to go: the same columns as the full export, so it can be used to restore
    $backup = New-OutputPath -Prefix $BackupPrefix
    $Entries | Select-Object Mailbox, User, Permission, Resolved, RawIdentity |
        Export-Csv -Path $backup -NoTypeInformation -Encoding UTF8
    Write-Muted (T 'Exo_BackupSaved' $backup)

    $ok = 0; $fail = 0; $i = 0
    foreach ($e in $Entries) {
        $i++
        Write-Progress -Activity (T 'Exo_BulkActivity') -Status "$i / $($Entries.Count): $($e.Mailbox)" `
            -PercentComplete ([int](($i / $Entries.Count) * 100))
        if (Invoke-RemoveRightEntry -Entry $e) { $ok++ } else { $fail++ }
    }
    Write-Progress -Activity (T 'Exo_BulkActivity') -Completed

    if ($fail -eq 0) { Write-Ok "`n$(T 'Exo_BulkSummary' $ok $fail)" } else { Write-Warn "`n$(T 'Exo_BulkSummary' $ok $fail)" }
}

function Remove-UserRightsOnMailbox {
    # Every permission (Send As, Send on Behalf, Full Access) of one user on the selected mailbox
    param([string]$Mailbox, $Rights)

    $raw      = Read-Answer (T 'Exo_AskUser')
    $userSmtp = Resolve-RecipientSmtp $raw
    $entries  = if ($userSmtp) {
        @($Rights | Where-Object User -eq $userSmtp)
    } else {
        # Unresolved: allow the raw identity of a deleted account
        @($Rights | Where-Object { $raw -and ($_.RawIdentity -eq $raw -or $_.User -eq $raw.ToLowerInvariant()) })
    }
    $label = if ($userSmtp) { $userSmtp } else { $raw }

    if ($entries.Count -eq 0) {
        if (-not $userSmtp) { Write-Fail (T 'Exo_UserNotFound' $raw) }
        else { Write-Muted (T 'Exo_NoPerms') }
        return
    }

    Write-Section (T 'Exo_PermsFor' $Mailbox $label)
    Show-RightEntries -Entries $entries
    Invoke-BulkRemoval -Entries $entries -BackupPrefix "Exchange_Rights_Removed_$label" `
        -ConfirmText (T 'Exo_ConfirmUserOnMailbox' $entries.Count $label $Mailbox) -LogLabel $label
}

function Remove-UserTenantRights {
    # A user's permissions on every mailbox, with the option to pick mailboxes
    # -UserSmtp: skip the question (used by the offboarding wizard)
    param([string]$UserSmtp)
    $raw  = if ($UserSmtp) { $UserSmtp } else { Read-Answer (T 'Exo_AskUserRemoveAll') }
    $smtp = Resolve-RecipientSmtp $raw
    if (-not $smtp) {
        Write-Fail (T 'Exo_UserNotFound' $raw)
        return
    }

    Write-Info "`n$(T 'Exo_Searching' $smtp)"
    # Always fresh data: removing a permission that is already gone only produces errors
    $found = @((Get-TenantRights -Refresh) | Where-Object User -eq $smtp | Sort-Object Mailbox, Permission)
    if ($found.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }

    $mailboxes = @($found | Select-Object -ExpandProperty Mailbox -Unique)
    Write-Section (T 'Exo_PermsFound')
    $digits    = ([string]$mailboxes.Count).Length
    $textWidth = ($mailboxes | ForEach-Object Length | Measure-Object -Maximum).Maximum
    for ($n = 0; $n -lt $mailboxes.Count; $n++) {
        $perms = ($found | Where-Object Mailbox -eq $mailboxes[$n] | ForEach-Object { $script:PermTitles[$_.Permission] }) -join ', '
        Write-PickItem ($n + 1) $mailboxes[$n] $perms -Digits $digits -TextWidth $textWidth
    }

    # A / Enter-for-all would be too easy to hit by accident: Enter cancels
    $pick = (Read-Answer (T 'Exo_AskPickMailboxes')).ToUpperInvariant()
    if (-not $pick) {
        Write-Muted (T 'Cancelled')
        return
    }
    $selected = if ($pick -in @('A', 'ALL', 'ALLE')) {
        $mailboxes
    } else {
        $idx = @(Split-UserInput $pick | ForEach-Object {
            $n = 0
            if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $mailboxes.Count) { $n - 1 }
        } | Select-Object -Unique)
        @($idx | ForEach-Object { $mailboxes[$_] })
    }
    if (@($selected).Count -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return
    }

    $entries = @($found | Where-Object { $_.Mailbox -in $selected })
    Invoke-BulkRemoval -Entries $entries -BackupPrefix "Exchange_Rights_Removed_$smtp" `
        -ConfirmText (T 'Exo_ConfirmUserTenant' $entries.Count $smtp @($selected).Count) -LogLabel $smtp
}

function Remove-AllRightsOnMailbox {
    # Everyone off this mailbox: every Send As, Send on Behalf and Full Access entry (incl. deleted accounts)
    param([string]$Mailbox, $Rights)

    $entries = @($Rights)
    if ($entries.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }
    Write-Warn "`n$(T 'Exo_WipeWarning' $entries.Count $Mailbox)"
    Show-RightEntries -Entries $entries -ShowUser
    Invoke-BulkRemoval -Entries $entries -BackupPrefix "Exchange_Rights_Removed_$Mailbox" `
        -ConfirmText (T 'Exo_ConfirmWipe' $entries.Count $Mailbox) -LogLabel '*'
}

# ===============================
# BULK GRANT (onboarding)
# ===============================
function Get-SharedMailboxList {
    # Shared mailboxes for the pick list; read once per session
    if ($null -eq $script:SharedMailboxList) {
        $script:SharedMailboxList = @(
            Get-EXOMailbox -RecipientTypeDetails SharedMailbox -ResultSize Unlimited -ErrorAction SilentlyContinue |
                ForEach-Object { ([string]$_.PrimarySmtpAddress).ToLowerInvariant() } | Sort-Object
        )
    }
    return , $script:SharedMailboxList
}

function Read-PermissionChoice {
    # "1,3" -> @('SendAs', 'FullAccess'); Enter = Full Access
    for ($n = 0; $n -lt $script:PermOrder.Count; $n++) {
        $perm = $script:PermOrder[$n]
        Write-Host '   ' -NoNewline
        Write-MenuKey ([string]($n + 1))
        Write-Host "  $($script:PermTitles[$perm])" -ForegroundColor $script:PermColors[$perm]
    }
    $raw = Read-Answer (T 'Exo_AskGrantPerms')
    if (-not $raw) { return @('FullAccess') }
    return @(Split-UserInput $raw | ForEach-Object {
        $n = 0
        if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $script:PermOrder.Count) { $script:PermOrder[$n - 1] }
    } | Select-Object -Unique | Sort-Object { $script:PermOrder.IndexOf($_) })
}

function Grant-UserTenantRights {
    # Onboarding: give one user permissions on several mailboxes at once
    # (e.g. Full Access + Send As on info, planning and magazijn).
    # -DefaultUser: Enter at the user question picks this one (the selected mailbox's owner).
    param([string]$DefaultUser)

    $prompt = if ($DefaultUser) { T 'Exo_AskUserGrantDefault' $DefaultUser } else { T 'Exo_AskUserGrant' }
    $raw = Read-Answer $prompt
    if (-not $raw) { $raw = $DefaultUser }
    if (-not $raw) { return }
    $userSmtp = Resolve-RecipientSmtp $raw
    if (-not $userSmtp) {
        Write-Fail (T 'Exo_UserNotFound' $raw)
        return
    }

    # ----- Mailboxes: shared mailboxes by number, or any mailbox by alias/address -----
    $shared = Get-SharedMailboxList
    if ($shared.Count -gt 0) {
        Write-Section (T 'Exo_SharedMailboxes')
        $digits    = ([string]$shared.Count).Length
        $textWidth = ($shared | ForEach-Object Length | Measure-Object -Maximum).Maximum
        for ($n = 0; $n -lt $shared.Count; $n++) {
            Write-PickItem ($n + 1) $shared[$n] -Digits $digits -TextWidth $textWidth -Current:($shared[$n] -eq $userSmtp)
        }
    }
    $pick = Read-Answer (T 'Exo_AskGrantMailboxes')
    if (-not $pick) {
        Write-Muted (T 'Cancelled')
        return
    }

    $targets = [System.Collections.Generic.List[object]]::new()   # @{ Smtp; Object }
    foreach ($item in (Split-UserInput $pick)) {
        $n   = 0
        $obj = if ([int]::TryParse($item, [ref]$n) -and $n -ge 1 -and $n -le $shared.Count) {
            Get-MailboxObject $shared[$n - 1]
        } else {
            Get-MailboxObject $item
        }
        if (-not $obj) {
            Write-Fail (T 'Exo_MailboxNotFound' $item)
            continue
        }
        $smtp = ([string]$obj.PrimarySmtpAddress).ToLowerInvariant()
        if ($smtp -eq $userSmtp) {
            Write-Muted (T 'Exo_SkipOwnMailbox' $smtp)
            continue
        }
        if (@($targets | Where-Object Smtp -eq $smtp).Count -eq 0) { $targets.Add(@{ Smtp = $smtp; Object = $obj }) }
    }
    if ($targets.Count -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return
    }

    # ----- Permissions -----
    Write-Section (T 'Exo_GrantWhichPerms')
    $perms = Read-PermissionChoice
    if ($perms.Count -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return
    }
    $autoMapping = $true
    if ($perms -contains 'FullAccess') { $autoMapping = Test-Yes (Read-Answer (T 'Exo_AskAutoMapping')) }

    # ----- Preview + confirmation -----
    Write-Section (T 'Exo_GrantPreview' $userSmtp)
    $permText = ($perms | ForEach-Object { $script:PermTitles[$_] }) -join ', '
    $width    = ($targets | ForEach-Object { $_.Smtp.Length } | Measure-Object -Maximum).Maximum
    foreach ($t in $targets) {
        Write-Host "    $($script:Glyph.Note) " -ForegroundColor $script:UiColor.Key -NoNewline
        Write-Host $t.Smtp.PadRight($width) -ForegroundColor $script:UiColor.Text -NoNewline
        Write-Host "  $permText" -ForegroundColor $script:UiColor.Muted
    }
    if ($perms -contains 'FullAccess') { Write-Muted (T 'Exo_GrantAutoMappingInfo' $autoMapping) }

    $total = $targets.Count * $perms.Count
    if (-not (Test-Yes (Read-Answer (T 'Exo_ConfirmGrant' $total $userSmtp $targets.Count)))) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog '-' $userSmtp 'All' 'BulkAdd' 'Cancel' 'User cancelled'
        return
    }

    # ----- Grant -----
    $ok = 0; $skip = 0; $fail = 0; $i = 0
    foreach ($t in $targets) {
        $i++
        Write-Progress -Activity (T 'Exo_GrantActivity') -Status "$i / $($targets.Count): $($t.Smtp)" `
            -PercentComplete ([int](($i / $targets.Count) * 100))
        $existing = Get-MailboxRights -MailboxObject $t.Object
        foreach ($perm in $perms) {
            switch (Invoke-AddRightEntry -Mailbox $t.Smtp -UserSmtp $userSmtp -Permission $perm `
                    -Existing $existing -AutoMapping $autoMapping) {
                'OK'   { $ok++ }
                'Skip' { $skip++ }
                default { $fail++ }
            }
        }
    }
    Write-Progress -Activity (T 'Exo_GrantActivity') -Completed

    $summary = T 'Exo_GrantSummary' $ok $skip $fail
    if ($fail -eq 0) { Write-Ok "`n$summary" } else { Write-Warn "`n$summary" }

    # Send As / on Behalf on a shared mailbox: offer to keep sent mail in that mailbox too
    if (@($perms | Where-Object { $_ -in @('SendAs', 'SendOnBehalf') }).Count -gt 0) {
        $sharedOff = @($targets | Where-Object {
            [string]$_.Object.RecipientTypeDetails -eq 'SharedMailbox' -and
            -not ([bool]$_.Object.MessageCopyForSentAsEnabled -and [bool]$_.Object.MessageCopyForSendOnBehalfEnabled)
        })
        if ($sharedOff.Count -gt 0 -and (Test-Yes (Read-Answer "`n$(T 'Sent_AskAfterGrant' $sharedOff.Count)"))) {
            foreach ($t in $sharedOff) { [void](Set-SentItemsCopy -Mailbox $t.Smtp -Enabled $true) }
        }
    }
}

# ===============================
# SENT ITEMS IN SHARED MAILBOXES
# ===============================
function Get-SentItemsCopyLabel {
    # AAN / UIT / DEELS for the menu hint
    param($MailboxObject)
    if (-not $MailboxObject) { return '?' }
    $sa  = [bool]$MailboxObject.MessageCopyForSentAsEnabled
    $sob = [bool]$MailboxObject.MessageCopyForSendOnBehalfEnabled
    if ($sa -and $sob) { return T 'Exo_On' }
    if (-not $sa -and -not $sob) { return T 'Exo_Off' }
    return T 'Sent_Partly'
}

function Set-SentItemsCopy {
    # Mail sent as / on behalf of the mailbox is also kept in that mailbox's Sent Items
    param([Parameter(Mandatory)][string]$Mailbox, [Parameter(Mandatory)][bool]$Enabled)
    try {
        Set-Mailbox -Identity $Mailbox -MessageCopyForSentAsEnabled $Enabled -MessageCopyForSendOnBehalfEnabled $Enabled -ErrorAction Stop
        $state = if ($Enabled) { T 'Exo_On' } else { T 'Exo_Off' }
        Write-Ok (T 'Sent_Set' $Mailbox $state)
        Write-ExoLog $Mailbox '-' 'SentItemsCopy' "Set=$Enabled" 'OK' ''
        return $true
    } catch {
        Write-Fail (T 'Sent_Error' $Mailbox $_.Exception.Message)
        Write-ExoLog $Mailbox '-' 'SentItemsCopy' "Set=$Enabled" 'Fail' $_.Exception.Message
        return $false
    }
}

function Switch-SentItemsCopy {
    param([Parameter(Mandatory)][string]$Mailbox, $MailboxObject)
    Write-Section (T 'Sent_Header')
    Write-Info (T 'Sent_Explain')
    Write-Muted (T 'Sent_Current' (Get-SentItemsCopyLabel $MailboxObject))

    $target = -not ([bool]$MailboxObject.MessageCopyForSentAsEnabled -and [bool]$MailboxObject.MessageCopyForSendOnBehalfEnabled)
    $prompt = if ($target) { T 'Sent_ConfirmOn' } else { T 'Sent_ConfirmOff' }
    if (-not (Test-Yes (Read-Answer $prompt))) {
        Write-Muted (T 'Cancelled')
        return
    }
    [void](Set-SentItemsCopy -Mailbox $Mailbox -Enabled $target)
}

# ===============================
# CALENDAR PERMISSIONS
# ===============================
$script:CalendarRoles = @(
    @{ Key = 'AvailabilityOnly'; Rights = 'AvailabilityOnly'; Flags = $null }
    @{ Key = 'LimitedDetails';   Rights = 'LimitedDetails';   Flags = $null }
    @{ Key = 'Reviewer';         Rights = 'Reviewer';         Flags = $null }
    @{ Key = 'Author';           Rights = 'Author';           Flags = $null }
    @{ Key = 'Editor';           Rights = 'Editor';           Flags = $null }
    @{ Key = 'Delegate';         Rights = 'Editor';           Flags = 'Delegate' }
    @{ Key = 'DelegatePrivate';  Rights = 'Editor';           Flags = 'Delegate,CanViewPrivateItems' }
)

function Get-CalendarFolderIdentity {
    # The calendar folder name follows the mailbox language (Agenda, Calendar, Kalender...)
    param([Parameter(Mandatory)][string]$Mailbox)
    try {
        $f = Get-EXOMailboxFolderStatistics -Identity $Mailbox -FolderScope Calendar -ErrorAction Stop |
            Where-Object FolderType -eq 'Calendar' | Select-Object -First 1
        if ($f -and $f.Name) { return "$($Mailbox):\$($f.Name)" }
    } catch {
        Write-Debug "Get-CalendarFolderIdentity: $($_.Exception.Message)"
    }
    return "$($Mailbox):\Calendar"
}

function Get-CalendarRights {
    param([Parameter(Mandatory)][string]$Folder)
    return @(Get-EXOMailboxFolderPermission -Identity $Folder -ErrorAction SilentlyContinue | ForEach-Object {
        [PSCustomObject]@{
            User   = [string]$_.User
            Rights = (@($_.AccessRights) -join ', ')
            Flags  = (@($_.SharingPermissionFlags | Where-Object { $_ -and "$_" -ne 'None' }) -join ', ')
        }
    })
}

function Show-CalendarRights {
    param([string]$Folder, $Entries)
    Write-Section (T 'Cal_Header')
    Write-Muted "    $Folder"
    if (@($Entries).Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }
    $width = [math]::Max(12, (@($Entries) | ForEach-Object { $_.User.Length } | Measure-Object -Maximum).Maximum)
    foreach ($e in $Entries) {
        Write-Host "    $($script:Glyph.Note) " -ForegroundColor $script:UiColor.Key -NoNewline
        Write-Host $e.User.PadRight($width) -ForegroundColor $script:UiColor.Text -NoNewline
        Write-Host "  $($e.Rights)" -ForegroundColor $script:UiColor.Muted -NoNewline
        if ($e.Flags) { Write-Host " ($($e.Flags))" -ForegroundColor $script:UiColor.Warn -NoNewline }
        Write-Host ''
    }
}

function Resolve-CalendarUser {
    # Default / Anonymous are special entries; everything else must be a real recipient
    param([string]$Raw)
    if ($Raw -in @('Default', 'Standaard', 'Standard')) { return 'Default' }
    if ($Raw -in @('Anonymous', 'Anoniem')) { return 'Anonymous' }
    return Resolve-RecipientSmtp $Raw
}

function Set-CalendarRight {
    # Changes an existing entry, or adds one when the user has none yet
    param([string]$Folder, [string]$User, $Role)
    $params = @{ Identity = $Folder; User = $User; AccessRights = $Role.Rights; Confirm = $false; ErrorAction = 'Stop' }
    if ($Role.Flags) { $params.SharingPermissionFlags = $Role.Flags }
    try {
        Set-MailboxFolderPermission @params | Out-Null
    } catch {
        Write-Debug "Set-MailboxFolderPermission: $($_.Exception.Message) - trying Add"
        Add-MailboxFolderPermission @params | Out-Null
    }
}

function Edit-CalendarRights {
    param([Parameter(Mandatory)][string]$Mailbox)

    $folder = Get-CalendarFolderIdentity $Mailbox
    while ($true) {
        Show-CalendarRights -Folder $folder -Entries (Get-CalendarRights $folder)
        Write-Host ''
        Write-PickItem 1 (T 'Cal_ActionSet')
        Write-PickItem 2 (T 'Cal_ActionRemove')
        $action = Read-Answer (T 'Cal_AskAction')
        if (-not $action) { return }

        switch ($action) {
            '1' {
                $users = Split-UserInput (Read-Answer (T 'Cal_AskUsers'))
                if ($users.Count -eq 0) { continue }
                Write-Section (T 'Cal_WhichRole')
                for ($n = 0; $n -lt $script:CalendarRoles.Count; $n++) {
                    Write-PickItem ($n + 1) (T "Cal_Role_$($script:CalendarRoles[$n].Key)")
                }
                $idx = Read-Index (T 'Cal_AskRole') $script:CalendarRoles.Count
                if ($idx -eq 0) {
                    Write-Muted (T 'Spo_InvalidSelection')
                    continue
                }
                $role = $script:CalendarRoles[$idx - 1]
                foreach ($u in $users) {
                    $id = Resolve-CalendarUser $u
                    if (-not $id) {
                        Write-Fail (T 'Exo_UserNotFound' $u)
                        continue
                    }
                    if ($role.Flags -and $id -in @('Default', 'Anonymous')) {
                        Write-Fail (T 'Cal_DelegateNeedsUser')
                        continue
                    }
                    $logPerm = "Calendar:$($role.Key)"
                    try {
                        Set-CalendarRight -Folder $folder -User $id -Role $role
                        Write-Ok (T 'Cal_Set' $id (T "Cal_Role_$($role.Key)"))
                        Write-ExoLog $Mailbox $id $logPerm 'Set' 'OK' ''
                    } catch {
                        Write-Fail (T 'Cal_Error' $id $_.Exception.Message)
                        Write-ExoLog $Mailbox $id $logPerm 'Set' 'Fail' $_.Exception.Message
                    }
                }
            }
            '2' {
                foreach ($u in (Split-UserInput (Read-Answer (T 'Cal_AskUsers')))) {
                    $id = Resolve-CalendarUser $u
                    if (-not $id) {
                        Write-Fail (T 'Exo_UserNotFound' $u)
                        continue
                    }
                    if ($id -in @('Default', 'Anonymous')) {
                        # These entries cannot be removed: set them to the lowest level
                        $role = $script:CalendarRoles | Where-Object Key -eq 'AvailabilityOnly'
                        if ($id -eq 'Anonymous') { $role = @{ Key = 'None'; Rights = 'None'; Flags = $null } }
                        try {
                            Set-CalendarRight -Folder $folder -User $id -Role $role
                            Write-Ok (T 'Cal_DefaultLowered' $id $role.Rights)
                            Write-ExoLog $Mailbox $id "Calendar:$($role.Key)" 'Set' 'OK' 'Lowered instead of removed'
                        } catch {
                            Write-Fail (T 'Cal_Error' $id $_.Exception.Message)
                        }
                        continue
                    }
                    if (-not (Confirm-Typed (T 'Cal_ConfirmRemove' $id))) {
                        Write-Muted (T 'Cancelled')
                        continue
                    }
                    try {
                        Remove-MailboxFolderPermission -Identity $folder -User $id -Confirm:$false -ErrorAction Stop
                        Write-Ok (T 'Cal_Removed' $id)
                        Write-ExoLog $Mailbox $id 'Calendar' 'Remove' 'OK' ''
                    } catch {
                        Write-Fail (T 'Cal_Error' $id $_.Exception.Message)
                        Write-ExoLog $Mailbox $id 'Calendar' 'Remove' 'Fail' $_.Exception.Message
                    }
                }
            }
            default { Write-Muted (T 'Spo_InvalidSelection') }
        }
    }
}

# ===============================
# COPY PERMISSIONS (A -> B)
# ===============================
function Get-UserCalendarRights {
    # Every calendar (other than the user's own) where this user has a permission.
    # Reads one calendar per mailbox: takes a moment on large tenants.
    param([Parameter(Mandatory)][string]$UserSmtp)

    $UserSmtp = $UserSmtp.ToLowerInvariant()
    # Folder permissions often show the display name instead of the address: match on both
    $names = @($UserSmtp)
    try {
        $r = Get-EXORecipient -Identity $UserSmtp -Properties DisplayName, Alias -ErrorAction Stop
        $names += @([string]$r.DisplayName, [string]$r.Alias)
    } catch {
        Write-Debug "Get-UserCalendarRights: $($_.Exception.Message)"
    }
    $names = @($names | Where-Object { $_ } | ForEach-Object { $_.ToLowerInvariant() } | Select-Object -Unique)

    $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -RecipientTypeDetails UserMailbox, SharedMailbox, RoomMailbox, EquipmentMailbox |
        Where-Object { ([string]$_.PrimarySmtpAddress).ToLowerInvariant() -ne $UserSmtp })

    $found = [System.Collections.Generic.List[object]]::new()
    $i = 0
    foreach ($m in $mailboxes) {
        $i++
        $smtp = ([string]$m.PrimarySmtpAddress).ToLowerInvariant()
        Write-Progress -Activity (T 'Cal_ScanActivity') -Status "$i / $($mailboxes.Count): $smtp" `
            -PercentComplete ([int](($i / [math]::Max(1, $mailboxes.Count)) * 100))
        $folder = Get-CalendarFolderIdentity $smtp
        foreach ($p in @(Get-EXOMailboxFolderPermission -Identity $folder -ErrorAction SilentlyContinue)) {
            $pSmtp = $null
            try { $pSmtp = [string]$p.User.RecipientPrincipal.PrimarySmtpAddress } catch { }
            $pName = ([string]$p.User).ToLowerInvariant()
            if (($pSmtp -and $pSmtp.ToLowerInvariant() -eq $UserSmtp) -or ($pName -and $pName -in $names)) {
                $found.Add([PSCustomObject]@{
                    Mailbox = $smtp
                    Folder  = $folder
                    User    = $UserSmtp
                    Rights  = (@($p.AccessRights) -join ', ')
                    Flags   = (@($p.SharingPermissionFlags | Where-Object { $_ -and "$_" -ne 'None' }) -join ', ')
                })
            }
        }
    }
    Write-Progress -Activity (T 'Cal_ScanActivity') -Completed
    return , $found
}

function Remove-UserCalendarRights {
    # A user's permissions on other people's calendars: show -> pick -> confirm -> CSV record -> remove
    param([Parameter(Mandatory)][string]$UserSmtp)

    Write-Info "`n$(T 'Cal_Searching' $UserSmtp)"
    $found = @(Get-UserCalendarRights -UserSmtp $UserSmtp | Sort-Object Mailbox)
    if ($found.Count -eq 0) {
        Write-Muted (T 'Cal_NoneFound' $UserSmtp)
        return
    }

    Write-Section (T 'Cal_Found' $UserSmtp)
    $digits    = ([string]$found.Count).Length
    $textWidth = ($found | ForEach-Object { $_.Mailbox.Length } | Measure-Object -Maximum).Maximum
    for ($n = 0; $n -lt $found.Count; $n++) {
        $detail = $found[$n].Rights
        if ($found[$n].Flags) { $detail += " ($($found[$n].Flags))" }
        Write-PickItem ($n + 1) $found[$n].Mailbox $detail -Digits $digits -TextWidth $textWidth
    }

    # Enter cancels, like the other bulk removals
    $pick = (Read-Answer (T 'Cal_AskPick')).ToUpperInvariant()
    if (-not $pick) {
        Write-Muted (T 'Cancelled')
        return
    }
    $selected = if ($pick -in @('A', 'ALL', 'ALLE')) {
        $found
    } else {
        @(Split-UserInput $pick | ForEach-Object {
            $n = 0
            if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $found.Count) { $n - 1 }
        } | Select-Object -Unique | ForEach-Object { $found[$_] })
    }
    if (@($selected).Count -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return
    }

    if (-not (Confirm-Typed (T 'Cal_ConfirmRemoveUser' @($selected).Count $UserSmtp))) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog '-' $UserSmtp 'Calendar' 'BulkRemove' 'Cancel' 'User cancelled'
        return
    }

    # Record of what is about to go, so it can be restored by hand if needed
    $backup = New-OutputPath -Prefix "Exchange_CalendarRights_Removed_$UserSmtp"
    $selected | Select-Object Mailbox, Folder, User, Rights, Flags |
        Export-Csv -Path $backup -NoTypeInformation -Encoding UTF8
    Write-Muted (T 'Exo_BackupSaved' $backup)

    $ok = 0; $fail = 0; $i = 0
    foreach ($e in $selected) {
        $i++
        Write-Progress -Activity (T 'Exo_BulkActivity') -Status "$i / $(@($selected).Count): $($e.Mailbox)" `
            -PercentComplete ([int](($i / @($selected).Count) * 100))
        try {
            Remove-MailboxFolderPermission -Identity $e.Folder -User $UserSmtp -Confirm:$false -ErrorAction Stop
            Write-ExoLog $e.Mailbox $UserSmtp "Calendar:$($e.Rights)" 'Remove' 'OK' ''
            $ok++
        } catch {
            Write-Fail "$($e.Mailbox): $($_.Exception.Message)"
            Write-ExoLog $e.Mailbox $UserSmtp "Calendar:$($e.Rights)" 'Remove' 'Fail' $_.Exception.Message
            $fail++
        }
    }
    Write-Progress -Activity (T 'Exo_BulkActivity') -Completed

    if ($fail -eq 0) { Write-Ok "`n$(T 'Exo_BulkSummary' $ok $fail)" } else { Write-Warn "`n$(T 'Exo_BulkSummary' $ok $fail)" }
}

function Copy-UserRights {
    # -Source: skip the first question (used by the user screen)
    param([string]$Source)
    $srcRaw = if ($Source) { $Source } else { Read-Answer (T 'Copy_AskSource') }
    if (-not $srcRaw) { return }
    $src = Resolve-RecipientSmtp $srcRaw
    if (-not $src) { Write-Fail (T 'Exo_UserNotFound' $srcRaw); return }

    $dstRaw = Read-Answer (T 'Copy_AskTarget')
    if (-not $dstRaw) { return }
    $dst = Resolve-RecipientSmtp $dstRaw
    if (-not $dst) { Write-Fail (T 'Exo_UserNotFound' $dstRaw); return }
    if ($dst -eq $src) { Write-Fail (T 'Copy_Same'); return }

    Write-Info "`n$(T 'Exo_Searching' $src)"
    $tenant  = Get-TenantRights -Refresh
    $entries = @($tenant | Where-Object { $_.User -eq $src -and $_.Mailbox -ne $dst } | Sort-Object Mailbox, Permission)
    if ($entries.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }

    # Pick list: the source's permissions per mailbox, with what the target already has
    $mailboxes = @($entries | Select-Object -ExpandProperty Mailbox -Unique)
    Write-Section (T 'Copy_Header' $src $dst)
    $digits    = ([string]$mailboxes.Count).Length
    $textWidth = ($mailboxes | ForEach-Object Length | Measure-Object -Maximum).Maximum
    for ($n = 0; $n -lt $mailboxes.Count; $n++) {
        $mbx    = $mailboxes[$n]
        $perms  = @($entries | Where-Object Mailbox -eq $mbx | ForEach-Object Permission)
        $have   = @($tenant | Where-Object { $_.Mailbox -eq $mbx -and $_.User -eq $dst } | ForEach-Object Permission)
        $detail = ($perms | ForEach-Object { $script:PermTitles[$_] }) -join ', '
        if (@($perms | Where-Object { $_ -notin $have }).Count -eq 0) { $detail += " $(T 'Copy_AlreadyAll')" }
        Write-PickItem ($n + 1) $mbx $detail -Digits $digits -TextWidth $textWidth
    }

    $pick = Read-Answer (T 'Copy_AskPick')
    $selected = if (-not $pick) {
        $mailboxes
    } else {
        @(Split-UserInput $pick | ForEach-Object {
            $n = 0
            if ([int]::TryParse($_, [ref]$n) -and $n -ge 1 -and $n -le $mailboxes.Count) { $mailboxes[$n - 1] }
        } | Select-Object -Unique)
    }
    if (@($selected).Count -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return
    }
    $todo = @($entries | Where-Object { $_.Mailbox -in $selected })

    $autoMapping = $true
    if (@($todo | Where-Object Permission -eq 'FullAccess').Count -gt 0) {
        $autoMapping = Test-Yes (Read-Answer (T 'Exo_AskAutoMapping'))
    }
    if (-not (Test-Yes (Read-Answer (T 'Copy_Confirm' $todo.Count $src $dst @($selected).Count)))) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog '-' $dst 'All' 'Copy' 'Cancel' "From $src - user cancelled"
        return
    }

    $ok = 0; $skip = 0; $fail = 0; $i = 0
    foreach ($e in $todo) {
        $i++
        Write-Progress -Activity (T 'Exo_GrantActivity') -Status "$i / $($todo.Count): $($e.Mailbox)" `
            -PercentComplete ([int](($i / $todo.Count) * 100))
        $existing = @($tenant | Where-Object Mailbox -eq $e.Mailbox)
        switch (Invoke-AddRightEntry -Mailbox $e.Mailbox -UserSmtp $dst -Permission $e.Permission `
                -Existing $existing -AutoMapping $autoMapping) {
            'OK'    { $ok++ }
            'Skip'  { $skip++ }
            default { $fail++ }
        }
    }
    Write-Progress -Activity (T 'Exo_GrantActivity') -Completed

    $summary = T 'Exo_GrantSummary' $ok $skip $fail
    if ($fail -eq 0) { Write-Ok "`n$summary" } else { Write-Warn "`n$summary" }
}

# ===============================
# OFFBOARDING WIZARD
# ===============================
function Invoke-OffboardStep {
    # Runs one wizard step with status line + audit log
    param([string]$Mailbox, [string]$Action, [string]$OkText, [scriptblock]$Script, [string]$User = '-')
    try {
        & $Script
        Write-Ok $OkText
        Write-ExoLog $Mailbox $User 'Offboarding' $Action 'OK' ''
    } catch {
        Write-Fail (T 'Off_StepError' $Action $_.Exception.Message)
        Write-ExoLog $Mailbox $User 'Offboarding' $Action 'Fail' $_.Exception.Message
    }
}

function Start-OffboardingWizard {
    # One flow: forward, Full Access for a colleague, auto-reply, convert to shared,
    # hide from the address book, then remove the user from other mailboxes and calendars.
    param([string]$DefaultUser)

    $prompt = if ($DefaultUser) { T 'Off_AskUserDefault' $DefaultUser } else { T 'Off_AskUser' }
    $raw = Read-Answer $prompt
    if (-not $raw) { $raw = $DefaultUser }
    if (-not $raw) { return }
    $obj = Get-MailboxObject $raw
    if (-not $obj) { Write-Fail (T 'Exo_MailboxNotFound' $raw); return }
    $smtp     = ([string]$obj.PrimarySmtpAddress).ToLowerInvariant()
    $isShared = [string]$obj.RecipientTypeDetails -eq 'SharedMailbox'

    Write-Section (T 'Off_Header' $smtp)
    Write-Muted (T 'Off_StateType' ([string]$obj.RecipientTypeDetails))
    if ($obj.ForwardingAddress -or $obj.ForwardingSmtpAddress) {
        Write-Muted (T 'Off_StateForward' (([string]($obj.ForwardingSmtpAddress ?? $obj.ForwardingAddress)) -replace '^smtp:', ''))
    }

    # ----- Collect choices -----
    $colleague = $null
    $cRaw = Read-Answer (T 'Off_AskColleague')
    if ($cRaw) {
        $colleague = Resolve-RecipientSmtp $cRaw
        if (-not $colleague) { Write-Fail (T 'Exo_UserNotFound' $cRaw); return }
        if ($colleague -eq $smtp) { Write-Fail (T 'Copy_Same'); return }
    }
    $doForward = $false; $doFullAccess = $false
    if ($colleague) {
        $doForward    = Test-Yes (Read-Answer (T 'Off_AskForward' $colleague))
        $doFullAccess = Test-Yes (Read-Answer (T 'Off_AskFullAccess' $colleague))
    }

    $replyText = $null
    if (Test-Yes (Read-Answer (T 'Off_AskAutoReply'))) {
        $name    = if ($obj.DisplayName) { [string]$obj.DisplayName } else { $smtp }
        $default = if ($colleague) { T 'Off_DefaultReply' $name $colleague } else { T 'Off_DefaultReplyNoContact' $name }
        Write-Muted "    $default"
        $custom    = Read-Answer (T 'Off_AskReplyText')
        $replyText = if ($custom) { $custom } else { $default }
    }

    $doConvert = $false
    if ($isShared) { Write-Muted (T 'Off_AlreadyShared') }
    else { $doConvert = Test-Yes (Read-Answer (T 'Off_AskConvert')) }
    $doHide        = Test-Yes (Read-Answer (T 'Off_AskHide'))
    $doRemoveOther = Test-Yes (Read-Answer (T 'Off_AskRemoveOther' $smtp))
    $doRemoveCal   = Test-Yes (Read-Answer (T 'Off_AskRemoveCalendar' $smtp))

    # ----- Plan + confirmation -----
    $plan = @()
    if ($doConvert)     { $plan += T 'Off_PlanConvert' }
    if ($doForward)     { $plan += T 'Off_PlanForward' $colleague }
    if ($doFullAccess)  { $plan += T 'Off_PlanFullAccess' $colleague }
    if ($replyText)     { $plan += T 'Off_PlanAutoReply' }
    if ($doHide)        { $plan += T 'Off_PlanHide' }
    if ($doRemoveOther) { $plan += T 'Off_PlanRemoveOther' }
    if ($doRemoveCal)   { $plan += T 'Off_PlanRemoveCalendar' }
    if ($plan.Count -eq 0) {
        Write-Muted (T 'Cancelled')
        return
    }
    Write-Section (T 'Off_PlanHeader' $smtp)
    foreach ($p in $plan) {
        Write-Host "    $($script:Glyph.Note) " -ForegroundColor $script:UiColor.Key -NoNewline
        Write-Host $p
    }
    if (-not (Confirm-Typed (T 'Off_Confirm' $smtp))) {
        Write-Muted (T 'Cancelled')
        Write-ExoLog $smtp '-' 'Offboarding' 'Wizard' 'Cancel' 'User cancelled'
        return
    }

    # ----- Execute -----
    Write-Host ''
    if ($doConvert) {
        Invoke-OffboardStep $smtp 'ConvertToShared' (T 'Off_DoneConvert') { Set-Mailbox -Identity $smtp -Type Shared -ErrorAction Stop }
    }
    if ($doForward) {
        Invoke-OffboardStep $smtp 'Forward' (T 'Off_DoneForward' $colleague) -User $colleague {
            Set-Mailbox -Identity $smtp -ForwardingAddress $colleague -DeliverToMailboxAndForward $true -ErrorAction Stop
        }
    }
    if ($doFullAccess) {
        [void](Invoke-AddRightEntry -Mailbox $smtp -UserSmtp $colleague -Permission 'FullAccess' `
            -Existing (Get-MailboxRights -MailboxObject $obj) -AutoMapping $true)
    }
    if ($replyText) {
        Invoke-OffboardStep $smtp 'AutoReply' (T 'Off_DoneAutoReply') {
            Set-MailboxAutoReplyConfiguration -Identity $smtp -AutoReplyState Enabled -ExternalAudience All `
                -InternalMessage $replyText -ExternalMessage $replyText -ErrorAction Stop
        }
    }
    if ($doHide) {
        Invoke-OffboardStep $smtp 'HideFromGAL' (T 'Off_DoneHide') { Set-Mailbox -Identity $smtp -HiddenFromAddressListsEnabled $true -ErrorAction Stop }
    }
    $script:TenantRightsCache = $null
    $script:SharedMailboxList = $null

    if ($doRemoveOther) {
        Write-Host ''
        Remove-UserTenantRights -UserSmtp $smtp
    }
    if ($doRemoveCal) {
        Write-Host ''
        Remove-UserCalendarRights -UserSmtp $smtp
    }
    if ($doConvert) {
        Write-Host ''
        Write-Note (T 'Off_LicenseNote')
    }
}

# ===============================
# FORWARDING OVERVIEW
# ===============================
function Get-AddressesFromText {
    # '"Jan" [SMTP:jan@contoso.com]' -> jan@contoso.com; plain names are kept as they are
    param([string]$Text)
    $hits = @([regex]::Matches($Text, '[\w.+\-]+@[\w\-]+(\.[\w\-]+)+') | ForEach-Object { $_.Value.ToLowerInvariant() })
    if ($hits.Count -gt 0) { return $hits }
    return @($Text)
}

function Show-ForwardingOverview {
    $accepted = @(Get-AcceptedDomain -ErrorAction SilentlyContinue | ForEach-Object { ([string]$_.DomainName).ToLowerInvariant() })
    $withRules = Test-Yes (Read-Answer (T 'Fwd_AskRules')) -DefaultNo

    Write-Info "`n$(T 'Fwd_Fetching')"
    $rows = [System.Collections.Generic.List[object]]::new()
    $add  = {
        param($Mailbox, $Address, $Source, $KeepCopy)
        $domain   = if ($Address -match '@(.+)$') { $Matches[1].ToLowerInvariant() } else { $null }
        $external = [bool]($domain -and $accepted.Count -gt 0 -and $domain -notin $accepted)
        $rows.Add([PSCustomObject]@{ Mailbox = $Mailbox; ForwardTo = $Address; Source = $Source; KeepCopy = $KeepCopy; External = $external })
    }

    $mailboxes = @(Get-EXOMailbox -ResultSize Unlimited -Properties ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward)
    $i = 0
    foreach ($m in $mailboxes) {
        $i++
        $smtp = ([string]$m.PrimarySmtpAddress).ToLowerInvariant()
        Write-Progress -Activity (T 'Fwd_Progress') -Status "$i / $($mailboxes.Count): $smtp" `
            -PercentComplete ([int](($i / [math]::Max(1, $mailboxes.Count)) * 100))
        if ($m.ForwardingSmtpAddress) {
            & $add $smtp (([string]$m.ForwardingSmtpAddress) -replace '^smtp:', '').ToLowerInvariant() (T 'Fwd_SourceSmtp') ([bool]$m.DeliverToMailboxAndForward)
        }
        if ($m.ForwardingAddress) {
            $to = Resolve-RecipientSmtp ([string]$m.ForwardingAddress)
            & $add $smtp ($to ?? [string]$m.ForwardingAddress) (T 'Fwd_SourceMailbox') ([bool]$m.DeliverToMailboxAndForward)
        }
        if ($withRules) {
            foreach ($r in @(Get-InboxRule -Mailbox $smtp -ErrorAction SilentlyContinue | Where-Object Enabled)) {
                foreach ($prop in @('ForwardTo', 'RedirectTo', 'ForwardAsAttachmentTo')) {
                    foreach ($target in @($r.$prop | Where-Object { $_ })) {
                        foreach ($a in (Get-AddressesFromText ([string]$target))) {
                            & $add $smtp $a (T 'Fwd_SourceRule' $r.Name) $null
                        }
                    }
                }
            }
        }
    }
    Write-Progress -Activity (T 'Fwd_Progress') -Completed

    if ($rows.Count -eq 0) {
        Write-Ok (T 'Fwd_None')
        return
    }
    Write-Section (T 'Fwd_Header' $rows.Count)
    $width = ($rows | ForEach-Object { $_.Mailbox.Length } | Measure-Object -Maximum).Maximum
    foreach ($r in ($rows | Sort-Object Mailbox)) {
        $glyph = if ($r.External) { $script:Glyph.Warn } else { $script:Glyph.Note }
        $color = if ($r.External) { $script:UiColor.Fail } else { $script:UiColor.Key }
        Write-Host "    $glyph " -ForegroundColor $color -NoNewline
        Write-Host "$($r.Mailbox.PadRight($width)) $($script:Glyph.Info) " -ForegroundColor $script:UiColor.Text -NoNewline
        Write-Host $r.ForwardTo -ForegroundColor ($r.External ? $script:UiColor.Fail : $script:UiColor.Text) -NoNewline
        Write-Host "  $($r.Source)" -ForegroundColor $script:UiColor.Muted
    }
    $ext = @($rows | Where-Object External).Count
    if ($ext -gt 0) { Write-Warn "`n$(T 'Fwd_External' $ext)" }

    $path = New-OutputPath -Prefix 'Exchange_Forwarding_Report'
    $rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-Muted (T 'Fwd_Saved' $path)
}

# ===============================
# ORPHANED PERMISSIONS (deleted accounts)
# ===============================
function Remove-OrphanedRights {
    Write-Info "`n$(T 'Orph_Searching')"
    # Only real SIDs: an entry that merely failed to resolve is never removed
    $entries = @((Get-TenantRights -Refresh) | Where-Object { -not $_.Resolved -and $_.RawIdentity -match '^S-1-\d+-' })
    if ($entries.Count -eq 0) {
        Write-Ok (T 'Orph_None')
        return
    }
    Write-Section (T 'Orph_Header' $entries.Count)
    foreach ($e in ($entries | Sort-Object Mailbox, Permission)) {
        Write-PermLine -Permission $e.Permission -Text "$($e.Mailbox)  $($e.RawIdentity)"
    }
    $mbxCount = @($entries | Select-Object -ExpandProperty Mailbox -Unique).Count
    Invoke-BulkRemoval -Entries $entries -BackupPrefix 'Exchange_Orphaned_Rights_Removed' `
        -ConfirmText (T 'Orph_Confirm' $entries.Count $mbxCount) -LogLabel 'orphaned'
}

# ===============================
# CREATE SHARED MAILBOX
# ===============================
function New-SharedMailboxWizard {
    # Returns the new mailbox's SMTP address (so the menu can open it), or $null
    $name = Read-Answer (T 'Shm_AskName')
    if (-not $name) { return $null }

    $domain = [string](Get-AcceptedDomain -ErrorAction SilentlyContinue | Where-Object Default | Select-Object -First 1).DomainName
    $alias  = ($name.ToLowerInvariant() -replace '\s+', '.' -replace '[^a-z0-9.\-]', '').Trim('.')
    if (-not $alias) { Write-Fail (T 'Shm_InvalidName'); return $null }
    $suggest = if ($domain) { "$alias@$($domain.ToLowerInvariant())" } else { $null }

    $addr = Read-Answer ($suggest ? (T 'Shm_AskAddressDefault' $suggest) : (T 'Shm_AskAddress'))
    if (-not $addr) { $addr = $suggest }
    if (-not $addr) { return $null }
    if ($addr -notmatch '@' -and $domain) { $addr = "$addr@$domain" }
    $addr = $addr.ToLowerInvariant()
    if ($addr -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Write-Fail (T 'Shm_InvalidAddress' $addr); return $null }
    $alias = $addr.Split('@')[0]
    if (Resolve-RecipientSmtp $addr) { Write-Fail (T 'Shm_Exists' $addr); return $null }

    # Who gets access
    $users = @()
    foreach ($u in (Split-UserInput (Read-Answer (T 'Shm_AskUsers')))) {
        $s = Resolve-RecipientSmtp $u
        if ($s) { $users += $s } else { Write-Fail (T 'Exo_UserNotFound' $u) }
    }
    $users = @($users | Select-Object -Unique)
    $perms = @(); $autoMapping = $true
    if ($users.Count -gt 0) {
        Write-Section (T 'Exo_GrantWhichPerms')
        $perms = Read-PermissionChoice
        if ($perms -contains 'FullAccess') { $autoMapping = Test-Yes (Read-Answer (T 'Exo_AskAutoMapping')) }
    }
    $sentCopy = Test-Yes (Read-Answer (T 'Shm_AskSentCopy'))

    # Overview + confirmation
    Write-Section (T 'Shm_PlanHeader')
    Write-Muted "    $name <$addr>"
    if ($users.Count -gt 0) {
        $permText = ($perms | ForEach-Object { $script:PermTitles[$_] }) -join ', '
        foreach ($u in $users) {
            Write-Host "    $($script:Glyph.Note) " -ForegroundColor $script:UiColor.Key -NoNewline
            Write-Host $u -NoNewline
            Write-Host "  $permText" -ForegroundColor $script:UiColor.Muted
        }
    }
    $sentText = if ($sentCopy) { T 'Exo_On' } else { T 'Exo_Off' }
    Write-Muted "    $(T 'Shm_PlanSent' $sentText)"
    if (-not (Test-Yes (Read-Answer (T 'Shm_Confirm' $addr)))) {
        Write-Muted (T 'Cancelled')
        return $null
    }

    try {
        New-Mailbox -Shared -Name $name -DisplayName $name -Alias $alias -PrimarySmtpAddress $addr -ErrorAction Stop | Out-Null
        Write-Ok (T 'Shm_Created' $addr)
        Write-ExoLog $addr '-' 'SharedMailbox' 'Create' 'OK' $name
    } catch {
        Write-Fail (T 'Shm_Error' $_.Exception.Message)
        Write-ExoLog $addr '-' 'SharedMailbox' 'Create' 'Fail' $_.Exception.Message
        return $null
    }
    $script:SharedMailboxList = $null

    # A new mailbox takes a moment before permissions can be set on it
    $obj = $null
    for ($try = 1; $try -le 12 -and -not $obj; $try++) {
        $obj = Get-MailboxObject $addr
        if (-not $obj) { Write-Muted (T 'Shm_Waiting'); Start-Sleep -Seconds 10 }
    }
    if (-not $obj) {
        Write-Warn (T 'Shm_NotReady')
        return $null
    }

    if ($sentCopy) { [void](Set-SentItemsCopy -Mailbox $addr -Enabled $true) }
    foreach ($u in $users) {
        foreach ($perm in $perms) {
            # Directly after creation Exchange sometimes still reports "not found": retry a few times
            for ($try = 1; $try -le 3; $try++) {
                $result = Invoke-AddRightEntry -Mailbox $addr -UserSmtp $u -Permission $perm -Existing @() -AutoMapping $autoMapping
                if ($result -ne 'Fail' -or $try -eq 3) { break }
                Write-Muted (T 'Shm_Retry')
                Start-Sleep -Seconds 15
            }
        }
    }
    return $addr
}

# ===============================
# MAIN LOOP
# ===============================
function Select-Mailbox {
    $in  = Read-Answer "`n$(T 'Exo_AskMailbox')"
    if (-not $in) { return $null }   # Enter = back
    $obj = Get-MailboxObject $in
    if (-not $obj) { Write-Fail (T 'Exo_MailboxNotFound' $in) }
    return $obj
}

function Get-SendFromAliasLabel {
    # Shown in the menu; read once and refreshed after a toggle
    if ($null -eq $script:SendFromAliasState) {
        $st = Get-SendFromAliasStatus
        $script:SendFromAliasState = if ($null -eq $st) { '?' } elseif ($st) { T 'Exo_On' } else { T 'Exo_Off' }
    }
    return $script:SendFromAliasState
}

function Show-ExoHeader {
    param([string]$Mailbox)
    Clear-UiScreen
    Show-Header (T 'Exo_Title') -Context @(
        , @((T 'Ui_Account'), $script:AdminUser)
        , @((T 'Ui_Mailbox'), $Mailbox)
    )
}

# ===============================
# SCREENS (called from the main menu)
# ===============================
function Initialize-ExoSession {
    # Module check + sign-in + audit log, once per session
    if (-not $script:ExoConnected) {
        Clear-UiScreen
        Show-Header (T 'Exo_Title')
    }
    if (-not $script:ExoModuleReady) {
        if (-not (Initialize-RequiredModule -Name 'ExchangeOnlineManagement' -MinimumVersion $script:ExoMinModuleVersion)) { return $false }
        $script:ExoModuleReady = $true
    }
    if (-not (Connect-Exo)) { return $false }
    if (-not $script:ExoLogFile) { $script:ExoLogFile = New-OutputPath -Prefix 'Exchange_Rights_Audit' -Audit }
    return $true
}

function Invoke-ExoTask {
    # A main-menu task without a screen of its own: sign in, run, pause
    param([Parameter(Mandatory)][scriptblock]$Action)
    if (-not (Initialize-ExoSession)) { Wait-UiContinue; return }
    Clear-UiScreen
    Show-ExoHeader
    & $Action
    Wait-UiContinue
}

function Start-ExoNewShared {
    # Create a shared mailbox, then open it in the mailbox screen
    if (-not (Initialize-ExoSession)) { Wait-UiContinue; return }
    Clear-UiScreen
    Show-ExoHeader
    $new = New-SharedMailboxWizard
    Wait-UiContinue
    if ($new) {
        $obj = Get-MailboxObject $new
        if ($obj) { Start-ExoMailboxScreen -MailboxObject $obj }
    }
}

# ----- User screen -----
function Read-ExoUser {
    $raw = Read-Answer "`n$(T 'Usr_AskUser')"
    if (-not $raw) { return $null }
    $smtp = Resolve-RecipientSmtp $raw
    if (-not $smtp) {
        Write-Fail (T 'Exo_UserNotFound' $raw)
        Wait-UiContinue
    }
    return $smtp
}

function Show-UserTenantRights {
    param([Parameter(Mandatory)][string]$UserSmtp)
    $found = @((Get-TenantRights) | Where-Object User -eq $UserSmtp | Sort-Object Mailbox, Permission)
    Write-Section (T 'Usr_RightsHeader')
    if ($found.Count -eq 0) {
        Write-Muted (T 'Exo_NoPerms')
        return
    }
    foreach ($f in $found) { Write-PermLine -Permission $f.Permission -Text $f.Mailbox }
}

function Start-ExoUserScreen {
    # Everything that starts with a person: onboarding, copy, remove, offboarding
    if (-not (Initialize-ExoSession)) { Wait-UiContinue; return }
    Clear-UiScreen
    Show-ExoHeader
    $user = Read-ExoUser

    while ($user) {
        Clear-UiScreen
        Show-Header (T 'Exo_Title') -Context @(
            , @((T 'Ui_Account'), $script:AdminUser)
            , @((T 'Ui_User'), $user)
        )
        Show-UserTenantRights -UserSmtp $user
        Show-Menu -Footer @((New-MenuItem 'G' (T 'Usr_ItemOther')), (New-MenuItem '0' (T 'Exo_BackToStart'))) -Sections @(
            @{ Title = T 'Exo_SecPerms'; Items = @(
                New-MenuItem 1 (T 'Usr_ItemGrant') -Hint 'onboarding'
                New-MenuItem 2 (T 'Usr_ItemCopy')
                New-MenuItem 3 (T 'Usr_ItemRemove') -Danger
                New-MenuItem 4 (T 'Usr_ItemRemoveCal') -Danger
            ) }
            @{ Title = T 'Usr_SecLeave'; Items = @(
                New-MenuItem 5 (T 'Exo_ItemOffboard') -Danger
            ) }
        )

        $acted  = $true
        $choice = Read-MenuChoice
        switch ($choice) {
            '1' { Grant-UserTenantRights -DefaultUser $user }
            '2' { Copy-UserRights -Source $user }
            '3' { Remove-UserTenantRights -UserSmtp $user }
            '4' { Remove-UserCalendarRights -UserSmtp $user }
            '5' { Start-OffboardingWizard -DefaultUser $user }
            'G' {
                $acted = $false
                $new   = Read-ExoUser
                if ($new) { $user = $new }
            }
            '0' { return }
            default { $script:UiFlash = T 'Invalid'; $acted = $false }
        }
        if ($acted) {
            $script:TenantRightsCache = $null   # show fresh rights after a change
            Wait-UiContinue
        }
    }
}

# ----- Mailbox screen -----
function Show-ExoMailboxMenu {
    param([string]$Mailbox, $Rights, $MailboxObject)
    Show-ExoHeader -Mailbox $Mailbox
    Show-Rights -Mailbox $Mailbox -Rights $Rights

    $add  = T 'Exo_Add'
    $rem  = T 'Exo_Remove'
    $rows = @()
    $k    = 1
    foreach ($perm in $script:PermOrder) {
        $rows += New-MenuRow -Label $script:PermTitles[$perm] -Color $script:PermColors[$perm] -Actions @(
            (New-MenuItem ([string]$k) $add), (New-MenuItem ([string]($k + 1)) $rem)
        )
        $k += 2
    }
    Show-Menu -Footer @((New-MenuItem 'M' (T 'Exo_ItemOtherMailbox')), (New-MenuItem '0' (T 'Exo_BackToStart'))) -Sections @(
        @{ Title = T 'Exo_SecPerms'; Items = $rows }
        @{ Title = T 'Exo_SecSettings'; Items = @(
            New-MenuItem 7 (T 'Exo_ItemCalendar')
            New-MenuItem 8 (T 'Exo_ItemSentCopy') -Hint (T 'Exo_Now' (Get-SentItemsCopyLabel $MailboxObject))
        ) }
        @{ Title = T 'Exo_SecCleanup'; Items = @(
            New-MenuItem 9  (T 'Exo_ItemUserHere') -Danger
            New-MenuItem 10 (T 'Exo_ItemWipe') -Danger
        ) }
    )
}

function Start-ExoMailboxScreen {
    # Everything about one mailbox. -MailboxObject: open this one directly
    param($MailboxObject)
    if (-not (Initialize-ExoSession)) { Wait-UiContinue; return }

    $obj = $MailboxObject
    if (-not $obj) {
        Clear-UiScreen
        Show-ExoHeader
        $obj = Select-Mailbox
        if (-not $obj) { return }
    }
    $mailbox = ([string]$obj.PrimarySmtpAddress).ToLowerInvariant()
    $mbxObj  = $obj
    $rights  = Get-MailboxRights -MailboxObject $obj

    while ($true) {
        Show-ExoMailboxMenu -Mailbox $mailbox -Rights $rights -MailboxObject $mbxObj
        $acted   = $true
        $changed = $false
        $choice  = Read-MenuChoice
        switch ($choice) {
            '1'  { Add-Right    $mailbox $rights 'SendAs';       $changed = $true }
            '2'  { Remove-Right $mailbox $rights 'SendAs';       $changed = $true }
            '3'  { Add-Right    $mailbox $rights 'SendOnBehalf'; $changed = $true }
            '4'  { Remove-Right $mailbox $rights 'SendOnBehalf'; $changed = $true }
            '5'  { Add-Right    $mailbox $rights 'FullAccess';   $changed = $true }
            '6'  { Remove-Right $mailbox $rights 'FullAccess';   $changed = $true }
            '7'  { Edit-CalendarRights -Mailbox $mailbox; $acted = $false }
            '8'  { Switch-SentItemsCopy -Mailbox $mailbox -MailboxObject $mbxObj; $changed = $true }
            '9'  { Remove-UserRightsOnMailbox -Mailbox $mailbox -Rights $rights; $changed = $true }
            '10' { Remove-AllRightsOnMailbox -Mailbox $mailbox -Rights $rights;  $changed = $true }
            'M'  {
                $acted = $false
                $new   = Select-Mailbox
                if ($new) {
                    $mailbox = ([string]$new.PrimarySmtpAddress).ToLowerInvariant()
                    $mbxObj  = $new
                    $rights  = Get-MailboxRights -MailboxObject $new
                }
            }
            '0'  { return }
            default { $script:UiFlash = T 'Invalid'; $acted = $false }
        }

        if ($changed) {
            $fresh = Get-MailboxObject $mailbox
            if ($fresh) { $mbxObj = $fresh; $rights = Get-MailboxRights -MailboxObject $fresh }
        }
        if ($acted) { Wait-UiContinue }
    }
}
