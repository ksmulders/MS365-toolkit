#Requires -Version 7.0
<#
.SYNOPSIS
    M365AdminToolkit - Exchange Online and SharePoint Online admin tasks in one menu.

.DESCRIPTION
    Pick a task from the main menu; when it is done you return to the menu.
    Start with a user (onboarding, offboarding, copy or remove permissions) or a
    mailbox (permissions, calendar, sent items), or run a tenant-wide check.
    You sign in to Exchange Online and SharePoint at most once per session.

.PARAMETER Tool
    Start a screen directly: User | Mailbox | HomePage | ResetPermissions.
    (Exchange is still accepted and opens the mailbox screen.)

.PARAMETER Language
    UI language: NL or EN. When omitted you are asked (default follows your OS language).

.PARAMETER UserPrincipalName
    Exchange Online admin account. Optional; skips the account picker.

.PARAMETER LoginMethod
    Auto (default) | Browser | NoWAM | DeviceCode. NoWAM only applies to Exchange Online.

.PARAMETER ClientId
    Client ID of the Entra ID app used by PnP.PowerShell (SharePoint tools).

.PARAMETER Tenant
    Tenant: contoso, contoso.onmicrosoft.com or any SharePoint URL of the tenant.

.PARAMETER SiteUrl
    SharePoint site to start with (used once).

.PARAMETER LibraryName
    Library title or ID for SPOResetUniquePermissions (used once).

.PARAMETER BatchSize
    Items per request for SPOResetUniquePermissions (1-1000). Default 200.

.PARAMETER LogFolder
    Folder for audit logs and exports. Default: Downloads in your home folder.

.PARAMETER DebugMode
    Show Debug and Verbose output.

.PARAMETER NoClear
    Do not clear the screen between menus (keeps all output in the scrollback).

.PARAMETER NoIntro
    Skip the start animation (any key also skips it).

.EXAMPLE
    ./M365AdminToolkit.ps1
.EXAMPLE
    ./M365AdminToolkit.ps1 -Language NL -Tenant contoso -ClientId 00000000-0000-0000-0000-000000000000
.EXAMPLE
    ./M365AdminToolkit.ps1 -Tool User -UserPrincipalName admin@contoso.com
#>
[CmdletBinding()]
param(
    [ValidateSet('User', 'Mailbox', 'HomePage', 'ResetPermissions', 'Exchange')]
    [string]$Tool,

    [ValidateSet('NL', 'EN')]
    [string]$Language,

    [string]$UserPrincipalName,

    [ValidateSet('Auto', 'Browser', 'NoWAM', 'DeviceCode')]
    [string]$LoginMethod = 'Auto',

    [string]$ClientId,

    [string]$Tenant,

    [string]$SiteUrl,

    [string]$LibraryName,

    [ValidateRange(1, 1000)]
    [int]$BatchSize = 200,

    [string]$LogFolder,

    [switch]$DebugMode,

    [switch]$NoClear,

    [switch]$NoIntro
)

. (Join-Path $PSScriptRoot 'lib/Common.ps1')
. (Join-Path $PSScriptRoot 'lib/SharePoint.ps1')
. (Join-Path $PSScriptRoot 'lib/EXORightsManager.Functions.ps1')
. (Join-Path $PSScriptRoot 'lib/SPOHomeManager.Functions.ps1')
. (Join-Path $PSScriptRoot 'lib/SPOResetUniquePermissions.Functions.ps1')

function Start-M365AdminToolkit {
    $actions = @{
        '1' = { Start-ExoUserScreen }
        '2' = { Start-ExoMailboxScreen }
        '3' = { Invoke-ExoTask { Show-ForwardingOverview } }
        '4' = { Invoke-ExoTask { Export-AllRights } }
        '5' = { Invoke-ExoTask { Remove-OrphanedRights } }
        '6' = { Start-ExoNewShared }
        '7' = { Invoke-ExoTask { Switch-SendFromAlias } }
        '8' = { Start-SPOHomeManager }
        '9' = { Start-SPOResetUniquePermissions }
    }
    $direct = @{ User = '1'; Mailbox = '2'; Exchange = '2'; HomePage = '8'; ResetPermissions = '9' }
    $choice = if ($script:Opt.Tool) { $direct[[string]$script:Opt.Tool] } else { $null }

    while ($true) {
        if (-not $choice) {
            # The Send From Alias state is only known once signed in to Exchange
            $sfaHint = if ($script:ExoConnected) { T 'Exo_Now' (Get-SendFromAliasLabel) } else { $null }

            Clear-UiScreen
            Show-Header (T 'Toolkit_Title') -Context @(, @((T 'Ui_Account'), $script:AdminUser))
            Show-Menu -Footer @(Get-ExitMenuItem -ForceExit) -Sections @(
                @{ Title = T 'Menu_SecExoManage'; Items = @(
                    New-MenuItem 1 (T 'Menu_User')    -Hint (T 'Menu_UserHint')
                    New-MenuItem 2 (T 'Menu_Mailbox') -Hint (T 'Menu_MailboxHint')
                ) }
                @{ Title = T 'Menu_SecExoAudit'; Items = @(
                    New-MenuItem 3 (T 'Exo_ItemForwarding')
                    New-MenuItem 4 (T 'Exo_ItemExport') -Hint 'CSV'
                    New-MenuItem 5 (T 'Exo_ItemOrphans') -Danger
                ) }
                @{ Title = T 'Menu_SecExoOrg'; Items = @(
                    New-MenuItem 6 (T 'Exo_ItemNewShared')
                    New-MenuItem 7 (T 'Exo_ItemSendFromAlias') -Hint $sfaHint
                ) }
                @{ Title = 'SharePoint Online'; Items = @(
                    New-MenuItem 8 (T 'Toolkit_Home')
                    New-MenuItem 9 (T 'Toolkit_Reset')
                ) }
            )
            $choice = Read-MenuChoice
        }

        if ($choice -eq '0') { return }
        if ($actions.ContainsKey($choice)) {
            # A failing task returns to the menu instead of closing the whole toolkit
            try { & $actions[$choice] } catch { Write-Fail (T 'ToolError' $_.Exception.Message); Wait-UiContinue }
        } else {
            $script:UiFlash = T 'Invalid'
        }
        $choice = $null
    }
}

if ($MyInvocation.InvocationName -ne '.') {
    Invoke-ToolkitEntry -Options $PSBoundParameters -Action { Start-M365AdminToolkit }
}
