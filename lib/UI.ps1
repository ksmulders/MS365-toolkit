# ============================================================
# M365AdminToolkit - console UI (dot-sourced by lib/Common.ps1)
# Boxes, grouped menus, status lines and prompts in one style.
# Modern terminals (Windows Terminal, VS Code, macOS/Linux) get
# rounded corners and check marks; the classic Windows console
# gets glyphs that every console font has.
# ============================================================

$script:UiFlash = $null   # one-off message shown under the next menu (e.g. "Invalid choice")

function Test-ModernTerminal {
    if (-not $IsWindows) { return $true }
    return [bool]($env:WT_SESSION -or $env:TERM_PROGRAM -or $env:ConEmuANSI -eq 'ON')
}

$script:Glyph = if (Test-ModernTerminal) {
    @{ TL = '╭'; TR = '╮'; BL = '╰'; BR = '╯'; H = '─'; V = '│'; Ok = '✓'; Fail = '✗'; Warn = '!'; Note = '•'; Info = '›'; Ask = '?'; Dash = '—' }
} else {
    @{ TL = '┌'; TR = '┐'; BL = '└'; BR = '┘'; H = '─'; V = '│'; Ok = '√'; Fail = '×'; Warn = '!'; Note = '•'; Info = '›'; Ask = '?'; Dash = '-' }
}

$script:UiColor = @{
    Border = 'DarkCyan'
    Key    = 'Cyan'
    Text   = 'White'
    Muted  = 'DarkGray'
    Ok     = 'Green'
    Warn   = 'Yellow'
    Fail   = 'Red'
    Danger = 'Red'
}

function Initialize-UiConsole {
    # Box-drawing characters need UTF-8 output (the Windows console default is an OEM code page)
    try { [Console]::OutputEncoding = [System.Text.Encoding]::UTF8 } catch {}
}

function Get-UiWidth {
    # Inner width of boxes and rules: follows the window, between 56 and 76 characters
    try { return [math]::Min(76, [math]::Max(56, [Console]::WindowWidth - 6)) } catch { return 64 }
}

function Limit-UiText {
    param([string]$Text, [int]$Max)
    if ($Max -lt 2) { return '' }
    if ($Text.Length -le $Max) { return $Text }
    return $Text.Substring(0, $Max - 1) + '…'
}

# ===============================
# BOXES
# ===============================
function Write-BoxTop {
    param([string]$Left, [string]$Right, [int]$Width = (Get-UiWidth))
    $g = $script:Glyph
    $l = if ($Left)  { "$($g.H) $Left " } else { '' }
    $r = if ($Right) { " $Right $($g.H)" } else { '' }
    $fill = [math]::Max(1, $Width - $l.Length - $r.Length)
    Write-Host "  $($g.TL)" -ForegroundColor $script:UiColor.Border -NoNewline
    if ($Left) {
        Write-Host "$($g.H) " -ForegroundColor $script:UiColor.Border -NoNewline
        Write-Host $Left -ForegroundColor $script:UiColor.Key -NoNewline
        Write-Host ' ' -NoNewline
    }
    Write-Host ($g.H * $fill) -ForegroundColor $script:UiColor.Border -NoNewline
    if ($Right) {
        Write-Host " $Right " -ForegroundColor $script:UiColor.Muted -NoNewline
        Write-Host $g.H -ForegroundColor $script:UiColor.Border -NoNewline
    }
    Write-Host $g.TR -ForegroundColor $script:UiColor.Border
}

function Write-BoxLine {
    # One line inside a box. -Segments: @( @{ Text = '...'; Color = 'Cyan' }, ... ) or plain strings
    param([object[]]$Segments = @(), [int]$Width = (Get-UiWidth))
    $g    = $script:Glyph
    $room = $Width - 2
    Write-Host "  $($g.V) " -ForegroundColor $script:UiColor.Border -NoNewline
    $used = 0
    foreach ($s in $Segments) {
        $text  = if ($s -is [System.Collections.IDictionary]) { [string]$s.Text } else { [string]$s }
        $color = if ($s -is [System.Collections.IDictionary] -and $s.Color) { $s.Color } else { $script:UiColor.Text }
        $text  = Limit-UiText $text ($room - $used)
        if (-not $text) { continue }
        Write-Host $text -ForegroundColor $color -NoNewline
        $used += $text.Length
    }
    Write-Host (' ' * [math]::Max(0, $room - $used)) -NoNewline
    Write-Host " $($g.V)" -ForegroundColor $script:UiColor.Border
}

function Write-BoxBottom {
    param([int]$Width = (Get-UiWidth))
    $g = $script:Glyph
    Write-Host "  $($g.BL)$($g.H * $Width)$($g.BR)" -ForegroundColor $script:UiColor.Border
}

function Show-Header {
    # ╭─ M365 Admin Toolkit ──────────── v3.2.0 ─╮
    # │ Exchange Online · EXORightsManager        │
    # │ Account   admin@contoso.com               │
    # ╰───────────────────────────────────────────╯
    param(
        [Parameter(Mandatory)][string]$Title,
        [object[]]$Context = @()   # pairs: @('Account', 'admin@contoso.com')
    )
    $w = Get-UiWidth
    Write-Host ''
    Write-BoxTop -Left 'M365 Admin Toolkit' -Right "v$($script:ToolkitVersion)" -Width $w
    Write-BoxLine -Segments @(@{ Text = $Title; Color = $script:UiColor.Text }) -Width $w
    $pairs = @($Context | Where-Object { $_ -and $_[1] })
    if ($pairs.Count -gt 0) {
        $labelWidth = ($pairs | ForEach-Object { ([string]$_[0]).Length } | Measure-Object -Maximum).Maximum + 3
        foreach ($p in $pairs) {
            Write-BoxLine -Width $w -Segments @(
                @{ Text = ([string]$p[0]).PadRight($labelWidth); Color = $script:UiColor.Muted }
                @{ Text = [string]$p[1]; Color = $script:UiColor.Text }
            )
        }
    }
    Write-BoxBottom -Width $w
}

# ===============================
# MENUS
# ===============================
function New-MenuItem {
    param([string]$Key, [string]$Text, [string]$Hint, [switch]$Danger)
    return @{ Key = $Key; Text = $Text; Hint = $Hint; Danger = [bool]$Danger }
}

function New-MenuRow {
    # A labelled row with several actions side by side: "Send As   [1] Add   [2] Remove"
    param([string]$Label, [string]$Color, [object[]]$Actions)
    return @{ Row = $true; Label = $Label; Color = $Color; Actions = $Actions }
}

function Write-MenuKey {
    param([string]$Key, [switch]$Danger)
    $color = if ($Danger) { $script:UiColor.Danger } else { $script:UiColor.Key }
    Write-Host '[' -ForegroundColor $script:UiColor.Muted -NoNewline
    Write-Host $Key -ForegroundColor $color -NoNewline
    Write-Host ']' -ForegroundColor $script:UiColor.Muted -NoNewline
}

function Show-Menu {
    # -Sections: @( @{ Title = 'Mailbox'; Items = @(New-MenuItem ..., New-MenuRow ...) } )
    # -Footer  : items shown on one line under a rule (navigation: other mailbox, back, exit)
    param([object[]]$Sections, [object[]]$Footer = @())

    $keyWidth = 2
    foreach ($s in $Sections) {
        foreach ($it in $s.Items) {
            $keys = if ($it.Row) { $it.Actions | ForEach-Object Key } else { $it.Key }
            foreach ($k in $keys) { $keyWidth = [math]::Max($keyWidth, ([string]$k).Length) }
        }
    }
    $textWidth = 0
    foreach ($s in $Sections) {
        foreach ($it in ($s.Items | Where-Object { -not $_.Row -and $_.Hint })) { $textWidth = [math]::Max($textWidth, $it.Text.Length) }
    }
    $labelWidth = 0
    foreach ($s in $Sections) {
        foreach ($it in ($s.Items | Where-Object { $_.Row })) { $labelWidth = [math]::Max($labelWidth, $it.Label.Length) }
    }

    foreach ($s in $Sections) {
        Write-Host ''
        Write-Host "  $(([string]$s.Title).ToUpperInvariant())" -ForegroundColor $script:UiColor.Muted
        foreach ($it in $s.Items) {
            Write-Host '   ' -NoNewline
            if ($it.Row) {
                Write-Host ($it.Label.PadRight($labelWidth + 3)) -ForegroundColor ($it.Color ?? $script:UiColor.Text) -NoNewline
                foreach ($a in $it.Actions) {
                    Write-Host (' ' * ($keyWidth - ([string]$a.Key).Length)) -NoNewline
                    Write-MenuKey $a.Key -Danger:$a.Danger
                    Write-Host (" {0,-10}" -f $a.Text) -NoNewline
                }
                Write-Host ''
                continue
            }
            Write-Host (' ' * ($keyWidth - ([string]$it.Key).Length)) -NoNewline
            Write-MenuKey $it.Key -Danger:$it.Danger
            $color = if ($it.Danger) { $script:UiColor.Danger } else { $script:UiColor.Text }
            $text  = if ($it.Hint) { $it.Text.PadRight($textWidth) } else { $it.Text }
            Write-Host "  $text" -ForegroundColor $color -NoNewline
            if ($it.Hint) { Write-Host "  $($it.Hint)" -ForegroundColor $script:UiColor.Muted -NoNewline }
            Write-Host ''
        }
    }

    Write-Host ''
    Write-Host "  $($script:Glyph.H * (Get-UiWidth))" -ForegroundColor $script:UiColor.Muted
    if ($Footer.Count -gt 0) {
        Write-Host '   ' -NoNewline
        foreach ($f in $Footer) {
            Write-Host (' ' * ($keyWidth - ([string]$f.Key).Length)) -NoNewline
            Write-MenuKey $f.Key
            Write-Host "  $($f.Text)      " -NoNewline
        }
        Write-Host ''
    }

    if ($script:UiFlash) {
        Write-Host ''
        Write-Fail $script:UiFlash
        $script:UiFlash = $null
    }
}

function Read-MenuChoice {
    param([string]$Prompt = (T 'MenuChoice'))
    Write-Host ''
    return (Read-Answer $Prompt).ToUpperInvariant()
}

function Get-ExitMenuItem {
    # Tool menus go "Back to main menu"; only the main menu itself shows "Exit"
    param([string]$Key = '0', [switch]$ForceExit)
    $text = if ($ForceExit) { T 'MenuExit' } else { T 'MenuBack' }
    return (New-MenuItem -Key $Key -Text $text)
}

# ===============================
# SCREEN FLOW
# ===============================
function Test-UiClear {
    # Clearing the screen hides debug output and breaks non-interactive runs: skip it there
    return ([Environment]::UserInteractive -and
            -not (Get-OptionSwitch 'NoClear') -and
            $script:DebugPreference -ne 'Continue' -and
            -not $env:M365TK_NO_PAUSE)
}

function Clear-UiScreen {
    if (Test-UiClear) { Clear-Host }
}

function Wait-UiContinue {
    # Pause after an action so its output stays readable before the menu redraws
    if (-not (Test-UiClear)) { return }
    Write-Host ''
    Write-Host "  $(T 'PressContinue')" -ForegroundColor $script:UiColor.Muted -NoNewline
    [void](Read-Host)
}

# ===============================
# STATUS LINES
# ===============================
function Write-UiStatus {
    param([string]$Text, [string]$Glyph, [string]$Color, [string]$TextColor)
    # Keep leading blank lines in front of the icon
    while ($Text.StartsWith("`n")) { Write-Host ''; $Text = $Text.Substring(1) }
    Write-Host '  ' -NoNewline
    if ($Glyph) { Write-Host "$Glyph " -ForegroundColor $Color -NoNewline } else { Write-Host '  ' -NoNewline }
    Write-Host $Text -ForegroundColor ($TextColor ? $TextColor : $Color)
}

function Write-Ok    { param([string]$Text) Write-UiStatus $Text $script:Glyph.Ok   $script:UiColor.Ok   }
function Write-Fail  { param([string]$Text) Write-UiStatus $Text $script:Glyph.Fail $script:UiColor.Fail }
function Write-Warn  { param([string]$Text) Write-UiStatus $Text $script:Glyph.Warn $script:UiColor.Warn }
function Write-Note  { param([string]$Text) Write-UiStatus $Text $script:Glyph.Note $script:UiColor.Warn $script:UiColor.Text }
function Write-Info  { param([string]$Text) Write-UiStatus $Text $script:Glyph.Info $script:UiColor.Key  $script:UiColor.Text }
function Write-Muted { param([string]$Text) Write-UiStatus $Text ''                 $script:UiColor.Muted }

function Write-Section {
    # Small heading inside a screen: "  ── PREVIEW ─────"
    param([string]$Title)
    $g    = $script:Glyph
    $head = "$($g.H)$($g.H) $(([string]$Title).TrimEnd(':', ' ').ToUpperInvariant()) "
    Write-Host ''
    Write-Host "  $head$($g.H * [math]::Max(3, (Get-UiWidth) - $head.Length))" -ForegroundColor $script:UiColor.Muted
}

function Write-PickItem {
    # Numbered line in a pick list: "  [ 12]  text  detail"
    param([int]$Number, [string]$Text, [string]$Detail, [int]$Digits = 2, [int]$TextWidth = 0, [switch]$Current)
    Write-Host '   ' -NoNewline
    Write-MenuKey ([string]$Number).PadLeft($Digits)
    Write-Host "  $($Text.PadRight($TextWidth))" -ForegroundColor ($Current ? $script:UiColor.Ok : $script:UiColor.Text) -NoNewline
    if ($Detail) { Write-Host "  $Detail" -ForegroundColor $script:UiColor.Muted -NoNewline }
    Write-Host ''
}

# ===============================
# START ANIMATION
# ===============================
function Test-UiKeyPressed {
    # A key during the animation skips it (and is swallowed, so it does not end up in the first prompt)
    try {
        if ([Console]::KeyAvailable) {
            while ([Console]::KeyAvailable) { [void][Console]::ReadKey($true) }
            return $true
        }
    } catch {}
    return $false
}

function Write-UiTyped {
    # Typewriter effect; returns $true when a key was pressed (the rest is then written at once)
    param([string]$Text, [string]$Color = 'Green', [int]$DelayMs = 6)
    for ($i = 0; $i -lt $Text.Length; $i++) {
        if (Test-UiKeyPressed) {
            Write-Host $Text.Substring($i) -ForegroundColor $Color -NoNewline
            return $true
        }
        Write-Host $Text[$i] -ForegroundColor $Color -NoNewline
        Start-Sleep -Milliseconds $DelayMs
    }
    return $false
}

function Show-Intro {
    # Short "hacker" boot animation (~3 s). Skipped with -NoIntro / M365TK_NO_INTRO,
    # in debug, -NoClear and non-interactive runs, and by pressing any key.
    if (-not (Test-UiClear) -or (Get-OptionSwitch 'NoIntro') -or $env:M365TK_NO_INTRO) { return }

    $cursorWasVisible = $true
    try { $cursorWasVisible = [Console]::CursorVisible } catch {}
    try {
        try { [Console]::CursorVisible = $false } catch {}
        $rnd = [System.Random]::new()
        Clear-Host

        # ----- 1. Memory dump burst -----
        Write-Host ''
        for ($i = 0; $i -lt 10; $i++) {
            $bytes = (1..12 | ForEach-Object { '{0:X2}' -f $rnd.Next(256) }) -join ' '
            $ascii = -join (1..12 | ForEach-Object { [char]$rnd.Next(33, 127) })
            Write-Host ('  0x{0:X6}  ' -f (0x7F3A00 + $i * 16)) -ForegroundColor DarkGray -NoNewline
            Write-Host "$bytes  " -ForegroundColor DarkGreen -NoNewline
            Write-Host $ascii -ForegroundColor Green
            Start-Sleep -Milliseconds 25
            if (Test-UiKeyPressed) { return }
        }

        # ----- 2. Logo "decrypts" -----
        $logo = if (Test-ModernTerminal) {
            @(
                '███╗   ███╗██████╗  ██████╗ ███████╗'
                '████╗ ████║╚════██╗██╔════╝ ██╔════╝'
                '██╔████╔██║ █████╔╝███████╗ ███████╗'
                '██║╚██╔╝██║ ╚═══██╗██╔═══██╗╚════██║'
                '██║ ╚═╝ ██║██████╔╝╚██████╔╝███████║'
                '╚═╝     ╚═╝╚═════╝  ╚═════╝ ╚══════╝'
            )
        } else {
            @(
                ' __  __ _____  __   ____ '
                '|  \/  |___ / / /_ | ___|'
                '| |\/| | |_ \| ''_ \|___ \'
                '| |  | |___) | (_) |___) |'
                '|_|  |_|____/ \___/|____/ '
            )
        }
        $noise  = '01#$%&@*+=<>/\|{}[]~'.ToCharArray()
        $frames = 14
        Clear-Host
        Write-Host ''
        $top = [Console]::CursorTop
        for ($f = 0; $f -le $frames; $f++) {
            [Console]::SetCursorPosition(0, $top)
            $share = $f / $frames
            $color = if ($f -eq $frames) { $script:UiColor.Key } else { 'Green' }
            foreach ($line in $logo) {
                $sb = [System.Text.StringBuilder]::new()
                foreach ($ch in $line.ToCharArray()) {
                    if ($ch -eq ' ' -or $f -eq $frames -or $rnd.NextDouble() -lt $share) { [void]$sb.Append($ch) }
                    else { [void]$sb.Append($noise[$rnd.Next($noise.Length)]) }
                }
                Write-Host "   $sb" -ForegroundColor $color
            }
            Start-Sleep -Milliseconds 45
            if (Test-UiKeyPressed) { return }
        }
        Write-Host ''
        Write-Host '   ' -NoNewline
        if (Write-UiTyped "ADMIN TOOLKIT  //  Exchange Online + SharePoint Online  //  v$($script:ToolkitVersion)" $script:UiColor.Border 4) { return }
        Write-Host "`n"

        # ----- 3. Boot log -----
        $steps = @(
            @('init core modules',            'OK',      'Green')
            @('load translations [NL/EN]',    'OK',      'Green')
            @('audit logging',                'ARMED',   'Green')
            @('uplink exchange online',       'STANDBY', 'Yellow')
            @('uplink sharepoint online',     'STANDBY', 'Yellow')
        )
        foreach ($st in $steps) {
            Write-Host '   > ' -ForegroundColor DarkGray -NoNewline
            if (Write-UiTyped $st[0] 'Green') { return }
            Write-Host (' ' + ('.' * [math]::Max(3, 30 - $st[0].Length)) + ' ') -ForegroundColor DarkGray -NoNewline
            Write-Host '[ ' -ForegroundColor DarkGray -NoNewline
            Write-Host $st[1] -ForegroundColor $st[2] -NoNewline
            Write-Host ' ]' -ForegroundColor DarkGray
            Start-Sleep -Milliseconds 70
        }

        # ----- 4. Progress bar -----
        Write-Host ''
        $cells = 32
        for ($i = 1; $i -le $cells; $i++) {
            $pct = [int](($i / $cells) * 100)
            Write-Host "`r   [" -ForegroundColor DarkGray -NoNewline
            Write-Host ('█' * $i) -ForegroundColor Green -NoNewline
            Write-Host ('░' * ($cells - $i)) -ForegroundColor DarkGreen -NoNewline
            Write-Host ('] {0,3}%' -f $pct) -ForegroundColor DarkGray -NoNewline
            Start-Sleep -Milliseconds 15
            if (Test-UiKeyPressed) { return }
        }
        Write-Host "`n"

        # ----- 5. Access granted -----
        foreach ($c in @('Green', 'DarkGreen', 'Green', 'DarkGreen', 'Green')) {
            Write-Host "`r   >>> ACCESS GRANTED <<<" -ForegroundColor $c -NoNewline
            Start-Sleep -Milliseconds 110
            if (Test-UiKeyPressed) { return }
        }
        Write-Host ''
        Start-Sleep -Milliseconds 350
    } catch {
        Write-Debug "Show-Intro: $($_.Exception.Message)"
    } finally {
        try { [Console]::CursorVisible = $cursorWasVisible } catch {}
        Clear-Host
    }
}
