# ============================================================
# M365AdminToolkit - shared helpers (dot-sourced by every script)
# Translations, prompts, settings, output folder, audit log,
# module checks, sign-in order and clean shutdown.
# ============================================================

$script:ToolkitRoot    = Split-Path -Parent $PSScriptRoot
$script:ToolkitVersion = '0.9.0'
$script:Lang           = 'EN'
$script:Opt            = @{}
$script:LogFiles       = [System.Collections.Generic.List[string]]::new()

. (Join-Path $PSScriptRoot 'UI.ps1')

# ===============================
# TRANSLATIONS
# ===============================
function Import-Translations {
    $path = Join-Path $script:ToolkitRoot 'Translations.psd1'
    $script:Strings = Import-PowerShellDataFile -Path $path -ErrorAction Stop
}

function T {
    # T 'Key' [format args...] -> text in the chosen language (falls back to EN, then to the key)
    param(
        [Parameter(Mandatory)][string]$Key,
        [Parameter(ValueFromRemainingArguments)][object[]]$FormatArgs
    )
    $text = $null
    if ($script:Strings) {
        $text = $script:Strings[$script:Lang][$Key]
        if ($null -eq $text) { $text = $script:Strings['EN'][$Key] }
    }
    if ($null -eq $text) { return $Key }
    if ($FormatArgs.Count -gt 0) { return ($text -f $FormatArgs) }
    return $text
}

# ===============================
# PROMPTS
# ===============================
function Read-Answer {
    # No catch on purpose: if input is gone (window closed, stdin ended) the script
    # stops and the finally-block still disconnects, instead of looping forever.
    # Styled prompt: "  ? Question › " (-Danger: "  ! Question › " for confirmations)
    param([Parameter(Mandatory)][string]$Prompt, [switch]$Danger)
    while ($Prompt.StartsWith("`n")) { Write-Host ''; $Prompt = $Prompt.Substring(1) }
    $glyph = if ($Danger) { $script:Glyph.Warn } else { $script:Glyph.Ask }
    $color = if ($Danger) { $script:UiColor.Danger } else { $script:UiColor.Key }
    Write-Host "  $glyph " -ForegroundColor $color -NoNewline
    Write-Host $Prompt -ForegroundColor ($Danger ? $script:UiColor.Warn : $script:UiColor.Text) -NoNewline
    Write-Host " $($script:Glyph.Info) " -ForegroundColor $script:UiColor.Muted -NoNewline
    return ([string](Read-Host)).Trim()
}

function Test-Yes {
    # Enter = default (yes, or no with -DefaultNo); Y/J/YES/JA = yes
    param([string]$Answer, [switch]$DefaultNo)
    $a = "$Answer".Trim().ToUpperInvariant()
    if ($a -eq '') { return (-not $DefaultNo) }
    return ($a -in @('Y', 'J', 'YES', 'JA'))
}

function Confirm-Typed {
    # Strict confirmation: the full word (YES/JA) must be typed
    param([Parameter(Mandatory)][string]$Prompt)
    return ((Read-Answer $Prompt -Danger).ToUpperInvariant() -eq (T 'YesWord'))
}

function Read-Index {
    # Numbered pick: returns 1..Max, or 0 for anything else
    param([Parameter(Mandatory)][string]$Prompt, [Parameter(Mandatory)][int]$Max)
    $n = 0
    if ([int]::TryParse((Read-Answer $Prompt), [ref]$n) -and $n -ge 1 -and $n -le $Max) { return $n }
    return 0
}

# ===============================
# SETTINGS: OPTIONS, LANGUAGE, DEBUG
# ===============================
function Get-OptionSwitch {
    param([string]$Name)
    $v = $script:Opt[$Name]
    if ($v -is [System.Management.Automation.SwitchParameter]) { return $v.IsPresent }
    return [bool]$v
}

function Initialize-Toolkit {
    param([System.Collections.IDictionary]$Options)

    $script:Opt = [hashtable]::new([StringComparer]::OrdinalIgnoreCase)
    if ($Options) { foreach ($k in $Options.Keys) { $script:Opt[$k] = $Options[$k] } }

    Initialize-UiConsole
    Import-Translations
    Show-Intro

    if ($script:Opt.Language) {
        $script:Lang = ([string]$script:Opt.Language).ToUpperInvariant()
    } else {
        $default = if ((Get-Culture).TwoLetterISOLanguageName -eq 'nl') { 'NL' } else { 'EN' }
        $answer  = (Read-Answer "Language / Taal (NL/EN) [$default]").ToUpperInvariant()
        $script:Lang = if ($answer -in @('NL', 'EN')) { $answer } else { $default }
    }

    $debugOn = Get-OptionSwitch 'DebugMode'
    if (-not $script:Opt.ContainsKey('DebugMode') -and [Environment]::UserInteractive) {
        $debugOn = Test-Yes (Read-Answer (T 'AskDebug')) -DefaultNo
    }
    if ($debugOn) {
        $script:DebugPreference   = 'Continue'
        $script:VerbosePreference = 'Continue'
        Write-Warn (T 'DebugOn')
    }

    $script:OutputFolder = Get-OutputFolder
}

# ===============================
# OUTPUT FOLDER + AUDIT LOG (real CSV, cross-platform)
# ===============================
function Get-OutputFolder {
    $folder = [string]$script:Opt.LogFolder
    if (-not $folder) {
        $homeDir = [Environment]::GetFolderPath('UserProfile')
        if (-not $homeDir) { $homeDir = $HOME }
        $folder = Join-Path $homeDir 'Downloads'
    }
    if (-not (Test-Path $folder)) {
        try { New-Item -ItemType Directory -Path $folder -Force | Out-Null } catch { $folder = $HOME }
    }
    return $folder
}

function New-OutputPath {
    # -Audit registers the file so its path is shown when the toolkit closes
    param([Parameter(Mandatory)][string]$Prefix, [switch]$Audit)
    $safe = $Prefix -replace '[\\/:*?"<>|\s]+', '_'
    $path = Join-Path $script:OutputFolder ('{0}_{1}.csv' -f $safe, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    if ($Audit -and -not $script:LogFiles.Contains($path)) { $script:LogFiles.Add($path) }
    return $path
}

function Write-AuditLog {
    # Appends one or more rows (ordered dictionaries) to a CSV; DateTime + Admin are added
    param([string]$Path, [System.Collections.IDictionary[]]$Rows)
    if (-not $Path -or -not $Rows -or $Rows.Count -eq 0) { return }
    try {
        $now = (Get-Date).ToString('s')
        $objects = foreach ($r in $Rows) {
            $o = [ordered]@{ DateTime = $now; Admin = $script:AdminUser }
            foreach ($k in $r.Keys) { $o[$k] = $r[$k] }
            [PSCustomObject]$o
        }
        $objects | Export-Csv -Path $Path -Append -NoTypeInformation -Encoding UTF8
    } catch {
        Write-Debug "Write-AuditLog failed: $($_.Exception.Message)"
    }
}

# ===============================
# MODULES
# ===============================
function Initialize-RequiredModule {
    param([Parameter(Mandatory)][string]$Name, [version]$MinimumVersion)

    if (Get-Module -Name $Name) { return $true }   # already loaded (combined toolkit)

    $mod = Get-Module -ListAvailable -Name $Name | Sort-Object Version -Descending | Select-Object -First 1
    $install = @{ Name = $Name; Scope = 'CurrentUser'; Force = $true; AllowClobber = $true; ErrorAction = 'Stop' }
    if ($MinimumVersion) { $install.MinimumVersion = $MinimumVersion }

    if (-not $mod) {
        Write-Note (T 'ModuleMissing' $Name)
        try { Install-Module @install } catch {
            Write-Fail (T 'ModuleInstallFail' $Name $_.Exception.Message)
            return $false
        }
    } elseif ($MinimumVersion -and $mod.Version -lt $MinimumVersion) {
        Write-Note (T 'ModuleOld' $Name $mod.Version $MinimumVersion)
        if (Test-Yes (Read-Answer (T 'AskUpdateModule'))) {
            try { Install-Module @install } catch {
                Write-Fail (T 'ModuleInstallFail' $Name $_.Exception.Message)
            }
        }
    }

    try {
        Import-Module $Name -ErrorAction Stop
        return $true
    } catch {
        Write-Fail (T 'ModuleLoadFail' $Name $_.Exception.Message)
        return $false
    }
}

# ===============================
# SIGN-IN ORDER
# ===============================
function Test-CanOpenBrowser {
    if ($env:SSH_CONNECTION -or $env:SSH_TTY) { return $false }
    if ($IsWindows -or $IsMacOS) { return $true }
    return [bool]($env:DISPLAY -or $env:WAYLAND_DISPLAY)
}

function Get-LoginMethodOrder {
    # -LoginMethod Auto tries the browser flows first, device code last (or only, without a GUI)
    param([Parameter(Mandatory)][string[]]$Supported)
    $method = if ($script:Opt.LoginMethod) { [string]$script:Opt.LoginMethod } else { 'Auto' }
    if ($method -ne 'Auto') { return @($method) }
    if (Test-CanOpenBrowser) { return $Supported }
    return @('DeviceCode')
}

# ===============================
# RETRY (throttling)
# ===============================
function Invoke-WithRetry {
    # Re-runs the whole script block on throttling (429/503), with exponential back-off
    param([Parameter(Mandatory, Position = 0)][scriptblock]$Script, [int]$Retries = 5)
    for ($attempt = 1; ; $attempt++) {
        try {
            return (& $Script)
        } catch {
            $msg = $_.Exception.Message
            $throttled = $msg -match '\b(429|503)\b|throttl|Too many requests|Server Unavailable'
            if (-not $throttled -or $attempt -ge $Retries) { throw }
            $wait = [int][math]::Min(120, 5 * [math]::Pow(2, $attempt - 1))
            Write-Debug "Throttled (attempt $attempt): waiting $wait s"
            Start-Sleep -Seconds $wait
        }
    }
}

# ===============================
# ENTRY + SHUTDOWN
# ===============================
function Close-ToolkitSessions {
    $closed = $false
    if ($script:ExoConnected) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch {}
        $script:ExoConnected = $false
        $closed = $true
    }
    if ($script:SpoConnectedUrl) {
        try { Disconnect-PnPOnline -ErrorAction SilentlyContinue } catch {}
        $script:SpoConnectedUrl = $null
        $closed = $true
    }
    if ($closed) { Write-Info "`n$(T 'SessionClosed')" }
    foreach ($f in $script:LogFiles) {
        if (Test-Path $f) { Write-Info (T 'LogFile' $f) }
    }
}

function Invoke-ToolkitEntry {
    param([System.Collections.IDictionary]$Options, [Parameter(Mandatory)][scriptblock]$Action)
    try {
        Initialize-Toolkit -Options $Options
        & $Action
    } finally {
        Close-ToolkitSessions
        # Keep the window open when started by double-click
        if ([Environment]::UserInteractive -and -not $env:M365TK_NO_PAUSE) {
            try { Write-Host "`n  $(T 'PressEnter')" -ForegroundColor DarkGray -NoNewline; Read-Host | Out-Null } catch {}
        }
    }
}
