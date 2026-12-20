# ============================================================
# Shared SharePoint Online helpers (PnP.PowerShell):
# tenant name, Client ID, sign-in, site and library selection.
# ============================================================

$script:GuidPattern = '^[0-9a-fA-F]{8}-([0-9a-fA-F]{4}-){3}[0-9a-fA-F]{12}$'

# ===============================
# TENANT + CLIENT ID
# ===============================
function ConvertTo-TenantShortName {
    # contoso | contoso-admin | contoso.onmicrosoft.com | https://contoso-admin.sharepoint.com/... -> contoso
    param([string]$Value)
    $v = "$Value".Trim().ToLowerInvariant()
    if (-not $v) { return $null }
    if ($v -match '^https?://') {
        try { $v = ([uri]$v).Host } catch { return $null }
    }
    $v = $v.Split('.')[0]
    foreach ($suffix in @('-admin', '-my')) {
        if ($v.EndsWith($suffix)) { $v = $v.Substring(0, $v.Length - $suffix.Length) }
    }
    if ($v -match '^[a-z0-9][a-z0-9-]*$') { return $v }
    return $null
}

function Get-SpoTenant {
    if ($script:SpoTenant) { return $script:SpoTenant }

    $fromOption = ConvertTo-TenantShortName ([string]$script:Opt.Tenant)
    if ($fromOption) { $script:SpoTenant = $fromOption; return $fromOption }

    while ($true) {
        $raw = Read-Answer (T 'Spo_AskTenant')
        if (-not $raw) { return $null }
        $t = ConvertTo-TenantShortName $raw
        if ($t) { $script:SpoTenant = $t; return $t }
        Write-Fail (T 'Spo_InvalidTenant' $raw)
    }
}

function Get-SpoClientId {
    # Order: -ClientId, then the environment variables PnP itself also reads, then ask
    if ($script:SpoClientId) { return $script:SpoClientId }

    foreach ($candidate in @($script:Opt.ClientId, $env:ENTRAID_APP_ID, $env:ENTRAID_CLIENT_ID, $env:AZURE_CLIENT_ID)) {
        if (-not [string]::IsNullOrWhiteSpace($candidate)) {
            $script:SpoClientId = ([string]$candidate).Trim()
            return $script:SpoClientId
        }
    }

    Write-Host ''
    (T 'Spo_ClientIdInfo') | ForEach-Object { Write-Muted $_ }
    while ($true) {
        $id = Read-Answer (T 'Spo_AskClientId')
        if (-not $id) { return $null }
        if ($id -match $script:GuidPattern) { $script:SpoClientId = $id; return $id }
        Write-Fail (T 'Spo_InvalidClientId')
    }
}

# ===============================
# SIGN-IN
# ===============================
function Get-SpoAdminIdentity {
    try {
        $user = (Get-PnPWeb -Includes CurrentUser -ErrorAction Stop).CurrentUser
        if ($user.Email) { return [string]$user.Email }
        if ($user.LoginName) { return ([string]$user.LoginName).Split('|')[-1] }
    } catch {}
    if ($env:USERNAME -and $env:USERDNSDOMAIN) { return "$env:USERNAME@$env:USERDNSDOMAIN" }
    return [Environment]::UserName
}

function Connect-Spo {
    param([Parameter(Mandatory)][string]$Url)

    $Url = $Url.TrimEnd('/')
    if ($script:SpoConnectedUrl -eq $Url) { return $true }

    $tenant = Get-SpoTenant
    if (-not $tenant) { return $false }
    $clientId = Get-SpoClientId
    if (-not $clientId) { return $false }

    # PnP has no separate "no WAM" flow: NoWAM behaves like Browser
    $methods = @(Get-LoginMethodOrder -Supported @('Browser', 'DeviceCode') |
        ForEach-Object { if ($_ -eq 'NoWAM') { 'Browser' } else { $_ } } |
        Select-Object -Unique)

    Write-Note (T 'Spo_Connecting' $Url)
    foreach ($method in $methods) {
        $params = @{ Url = $Url; ClientId = $clientId; Tenant = "$tenant.onmicrosoft.com"; ErrorAction = 'Stop' }
        if ($method -eq 'DeviceCode') {
            $params.DeviceLogin = $true
            Write-Note (T 'Login_DeviceCode')
        } else {
            $params.Interactive = $true
        }
        Write-Debug ('Connect-PnPOnline ' + (($params.Keys | ForEach-Object { "-$_" }) -join ' '))
        try {
            Connect-PnPOnline @params
            $script:SpoConnectedUrl = $Url
            if (-not $script:SpoSignedIn) {
                $script:SpoSignedIn = $true
                $script:AdminUser   = Get-SpoAdminIdentity
                Write-Ok (T 'Connected' $script:AdminUser)
            }
            return $true
        } catch {
            Write-Fail (T 'LoginFailed' $_.Exception.Message)
        }
    }
    Write-Fail (T 'Spo_LoginGaveUp')
    return $false
}

# ===============================
# SITE + LIBRARY SELECTION
# ===============================
function Get-WebRelativePath {
    # /sites/Klant/Shared Documents/Forms/AllItems.aspx -> Shared Documents/Forms/AllItems.aspx
    param([string]$ServerRelativeUrl, [string]$WebServerRelativeUrl)
    $path = "$ServerRelativeUrl"
    $web  = "$WebServerRelativeUrl".TrimEnd('/')
    if ($web -and $path.StartsWith("$web/", [StringComparison]::OrdinalIgnoreCase)) {
        $path = $path.Substring($web.Length)
    }
    return $path.TrimStart('/')
}

function Select-SpoSite {
    # Returns a site URL or $null. A full URL is used directly (no admin role needed);
    # otherwise the sites are listed via the tenant admin site.
    if ($script:Opt.SiteUrl -and -not $script:SiteUrlUsed) {
        $script:SiteUrlUsed = $true
        $answer = [string]$script:Opt.SiteUrl
    } else {
        $answer = Read-Answer "`n$(T 'Spo_AskSite')"
    }

    if ($answer -match '^https://') {
        $url = $answer.TrimEnd('/')
        if (-not $script:SpoTenant) { $script:SpoTenant = ConvertTo-TenantShortName $url }
        Write-Info (T 'Spo_Selected' $url)
        return $url
    }

    $tenant = Get-SpoTenant
    if (-not $tenant) { return $null }

    if (-not $script:SpoSiteCache) {
        if (-not (Connect-Spo -Url "https://$tenant-admin.sharepoint.com")) { return $null }
        Write-Info (T 'Spo_FetchingSites')
        try {
            $script:SpoSiteCache = @(Get-PnPTenantSite -ErrorAction Stop | Sort-Object Url)
        } catch {
            Write-Fail (T 'Spo_SitesFailed' $_.Exception.Message)
            return $null
        }
    }

    $sites = $script:SpoSiteCache
    if ($answer) {
        $pattern = '*' + [WildcardPattern]::Escape($answer) + '*'
        $sites = @($sites | Where-Object { $_.Url -like $pattern -or $_.Title -like $pattern })
    }
    if ($sites.Count -eq 0) {
        Write-Fail (T 'Spo_NoSites')
        return $null
    }

    $max   = 150
    $shown = @($sites | Select-Object -First $max)
    $digits    = ([string]$shown.Count).Length
    $textWidth = [math]::Min(60, ($shown | ForEach-Object { ([string]$_.Url).Length } | Measure-Object -Maximum).Maximum)
    Write-Host ''
    for ($i = 0; $i -lt $shown.Count; $i++) {
        Write-PickItem ($i + 1) $shown[$i].Url $shown[$i].Title -Digits $digits -TextWidth $textWidth
    }
    if ($sites.Count -gt $max) { Write-Muted (T 'Spo_SitesTruncated' $max $sites.Count) }

    $n = Read-Index (T 'Spo_PickNumber') $shown.Count
    if ($n -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return $null
    }
    $url = ([string]$shown[$n - 1].Url).TrimEnd('/')
    Write-Info (T 'Spo_Selected' $url)
    return $url
}

function Select-SpoLibrary {
    # Document libraries only (template 101), hidden system libraries excluded
    Write-Info (T 'Spo_FetchingLibraries')
    try {
        $libs = @(Get-PnPList -ErrorAction Stop |
            Where-Object { $_.BaseTemplate -eq 101 -and -not $_.Hidden } |
            Sort-Object Title)
    } catch {
        Write-Fail (T 'Spo_LibrariesFailed' $_.Exception.Message)
        return $null
    }
    if ($libs.Count -eq 0) {
        Write-Fail (T 'Spo_NoLibraries')
        return $null
    }

    if ($script:Opt.LibraryName -and -not $script:LibraryNameUsed) {
        $script:LibraryNameUsed = $true
        $name = [string]$script:Opt.LibraryName
        $hit  = $libs | Where-Object { $_.Title -eq $name -or [string]$_.Id -eq $name } | Select-Object -First 1
        if ($hit) { return $hit }
        Write-Note (T 'Spo_LibraryNotFound' $name)
    }

    $digits    = ([string]$libs.Count).Length
    $textWidth = ($libs | ForEach-Object { ([string]$_.Title).Length } | Measure-Object -Maximum).Maximum
    Write-Host ''
    for ($i = 0; $i -lt $libs.Count; $i++) {
        Write-PickItem ($i + 1) $libs[$i].Title (T 'Spo_ItemCount' $libs[$i].ItemCount) -Digits $digits -TextWidth $textWidth
    }
    $n = Read-Index (T 'Spo_PickNumber') $libs.Count
    if ($n -eq 0) {
        Write-Muted (T 'Spo_InvalidSelection')
        return $null
    }
    return $libs[$n - 1]
}
