#Requires -Version 5.1
<#
.SYNOPSIS
    STEP 1 of 2 - Download Java updates for offline patching (run on a Windows PC with internet).

.DESCRIPTION
    Automatic (public sources, no login):
      * OpenJDK for Oracle Linux 8 / 9 - newest java-<major>-openjdk* RPMs from yum.oracle.com
        (AppStream). Debug/fastdebug/portable builds are skipped.
      * IBM Java 8 for Linux x86_64 - newest SDK + JRE (.tgz with .sig, and .rpm) from IBM's
        public download server (public.dhe.ibm.com).

    Vendor login required (Oracle MOS / oracle.com, IBM Fix Central, Red Hat portal):
      * The script reads Oracle's release notes, tells you the newest Oracle Java 7 and 8 update and
        the exact file names to get, then imports whatever you put in <Root>\Drop:
        Oracle JDK/JRE/Server JRE (.exe/.msi/.rpm/.tar.gz or the MOS patch .zip), IBM Java 7.1 or IBM
        Java for Windows, Red Hat build of OpenJDK for Windows. Windows installers must carry the
        vendor's valid signature; every file gets a SHA-256 in the manifest. It also tells you when
        the Oracle files you dropped are older than the newest release.
      * Oracle JRE 8 for Windows (x64 + x86) and Linux x64 (.rpm, .tar.gz) is downloaded automatically
        from java.com (public, no login; Oracle signature checked). -SkipJavaCom turns this off.
      * Oracle JDK releases under the free NFTC licence (today JDK 25 LTS and JDK 27) for Windows x64 are
        downloaded automatically from download.oracle.com, checked against Oracle's SHA-256 and
        signature, and named with their real version. -SkipOracleJdk turns this off.
      * Oracle JDK 11 / 17 / 21 (OTN licence) need your Oracle login: the script prints the newest version
        of each and imports what you drop. Java 9 and 10 get no fixes since 2018 - the installer reports them.
      * Your Oracle login is never typed into this script: My Oracle Support has no supported
        download API, so login-gated files are downloaded in your browser.

    Proxy: found automatically - the Windows/Edge/Chrome settings (incl. .pac auto-config), Edge/Chrome
    policy, Firefox's own settings, the WinHTTP proxy and HTTPS_PROXY are each tested against oracle.com.
    A proxy login uses your Windows sign-in first; if the proxy refuses it you are asked for an account
    (kept in memory only). The working proxy (never a password) is remembered in <Root>\proxy-settings.json.
    If nothing works you can type the proxy address shown in your browser. -Proxy / -ProxyCredential
    override the detection.

    Output: <Root>\java-manifest.json (+ java-manifest.tsv for the Linux installer), Linux\OL8|OL9\openjdk,
    Linux\IBM\Java8.0, Oracle\Java7|8\<os>-<arch>, IBM\..., RedHat\..., Logs\, Drop\.

.EXAMPLE
    .\1-Download-JavaPatches.ps1
.EXAMPLE
    .\1-Download-JavaPatches.ps1 -DownloadRoot D:\JavaPatches -Select 1,2,3,4 -OpenJdkMajors 1.8.0,17,21
.EXAMPLE
    .\1-Download-JavaPatches.ps1 -DownloadRoot D:\JavaPatches -Proxy proxy.company.local:8080 -ProxyUseDefaultCredentials
#>
[CmdletBinding()]
param(
    [string]   $DownloadRoot = 'C:\JavaPatches',
    [int[]]    $Select,
    [string[]] $OpenJdkMajors,
    [switch]   $IncludeIbmSfj,
    [switch]   $SkipJavaCom,
    [switch]   $SkipOracleJdk,
    [string]   $Proxy,
    [switch]   $ProxyUseDefaultCredentials,
    [System.Management.Automation.PSCredential] $ProxyCredential,
    [ValidateRange(1, 10)]
    [int]      $MaxRetries = 4
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Off
$Script:LogFile    = $null
$Script:WebSession = $null
$Script:Stats      = @{ New = 0; Skipped = 0; Failed = 0; Imported = 0 }

# Verified sources
$Script:OlRepo = @{
    '8' = 'https://yum.oracle.com/repo/OracleLinux/OL8/appstream/x86_64'
    '9' = 'https://yum.oracle.com/repo/OracleLinux/OL9/appstream/x86_64'
}
$Script:IbmBase = 'https://public.dhe.ibm.com/ibmdl/export/pub/systems/cloud/runtimes/java'
$Script:OracleRelNotes = @{
    '8' = 'https://www.oracle.com/java/technologies/javase/8all-relnotes.html'
    '7' = 'https://www.oracle.com/java/technologies/javase/7-support-relnotes.html'
}
$Script:JavaComManual   = 'https://www.java.com/en/download/manual.jsp'
$Script:OracleDownloads = 'https://www.oracle.com/java/technologies/downloads/'
# Oracle Java families that get no fixes any more (non-LTS or retired): installs are reported, never "patched"
$Script:OracleEolFamilies = @('9', '10', '12', '13', '14', '15', '16', '18', '19', '20', '22', '23', '24', '26')
# OpenJDK sub-packages kept (suffix after java-<major>-openjdk)
$Script:OpenJdkKeep = '^(|-headless|-devel|-javadoc|-javadoc-zip|-demo|-src|-jmods|-static-libs)$'

#region ------------------------------------------------------------------ shared helpers (from the Office downloader)
function Write-Log {
    param(
        [Parameter(Mandatory)][AllowEmptyString()][string]$Message,
        [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP')][string]$Level = 'INFO'
    )
    $line  = '[{0}] [{1,-5}] {2}' -f (Get-Date -Format 'yyyy-MM-dd HH:mm:ss'), $Level, $Message
    $color = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' } }
    Write-Host $line -ForegroundColor $color
    if ($Script:LogFile) { try { Add-Content -LiteralPath $Script:LogFile -Value $line -Encoding UTF8 } catch { } }
}

function Read-YesNo {
    param([string]$Prompt, [bool]$Default = $true)
    $suffix = if ($Default) { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $a = Read-Host "$Prompt $suffix"
        if ([string]::IsNullOrWhiteSpace($a)) { return $Default }
        if ($a.Trim() -match '^(y|yes)$') { return $true }
        if ($a.Trim() -match '^(n|no)$')  { return $false }
    }
}

function Read-MultiSelection {
    param([string]$Prompt, [int]$Max)
    while ($true) {
        $raw = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($raw)) { continue }
        $raw = $raw.Trim()
        if ($raw -match '^(a|all)$')       { return @(1..$Max) }
        if ($raw -match '^(q|quit|exit)$') { return @(-1) }
        $sel = New-Object System.Collections.Generic.List[int]
        $bad = $false
        foreach ($part in ($raw -split '[,;\s]+')) {
            if (-not $part) { continue }
            if ($part -match '^(\d+)-(\d+)$') {
                $a = [int]$Matches[1]; $b = [int]$Matches[2]
                if ($a -gt $b) { $t = $a; $a = $b; $b = $t }
                foreach ($n in $a..$b) { if ($n -ge 1 -and $n -le $Max) { $sel.Add($n) } else { $bad = $true } }
            }
            elseif ($part -match '^\d+$') {
                $n = [int]$part
                if ($n -ge 1 -and $n -le $Max) { $sel.Add($n) } else { $bad = $true }
            }
            else { $bad = $true }
        }
        if ($bad -or $sel.Count -eq 0) {
            Write-Host '  Invalid selection. Examples: 1   1,3   2-5   A (all)   Q (quit)' -ForegroundColor Yellow
            continue
        }
        return @($sel | Sort-Object -Unique)
    }
}

function Invoke-WithRetry {
    param([scriptblock]$ScriptBlock, [string]$Activity, [int]$Attempts = $MaxRetries)
    $try = 0
    while ($true) {
        $try++
        try { return (& $ScriptBlock) }
        catch {
            if ($try -ge $Attempts) { throw }
            $delay = [int][math]::Min(60, 5 * [math]::Pow(2, $try - 1))
            Write-Log "$Activity failed (attempt $try/$Attempts): $($_.Exception.Message) - retrying in $delay s" WARN
            Start-Sleep -Seconds $delay
        }
    }
}

#region ------------------------------------------------------------------ proxy: find the browser's proxy and test it
# The browser's proxy can come from: Windows/Edge/Chrome settings (manual or a .pac auto-config file),
# Edge/Chrome group policy, Firefox's own settings, the WinHTTP system proxy or HTTPS_PROXY.
# Each candidate is tested against Oracle's site; the first that works is used for every download.
# A proxy login is tried with your Windows sign-in first (like the browser does); only if the proxy
# refuses that are you asked. Passwords are kept in memory only - never written to disk or the log.
$Script:ProxyUri          = $null     # explicit proxy "http://host:port"; $null = Windows settings / direct
$Script:ProxyCred         = $null     # PSCredential typed by you (memory only)
$Script:ProxyDefaultCreds = $false    # use your Windows sign-in for the proxy
$Script:WebProxy          = $null     # System.Net.IWebProxy used by every request
$Script:ProxyTestUris     = @('https://yum.oracle.com/', 'https://www.oracle.com/')

function ConvertTo-ProxyUri {
    param([string]$Value)
    $v = ([string]$Value).Trim().Trim('"')
    if (-not $v) { return $null }
    if ($v -match '[=;]') {
        # "http=host:8080;https=host:8443;ftp=..." - prefer the https entry
        $map = @{}
        foreach ($part in ($v -split ';')) { if ($part -match '^\s*([a-z]+)=(.+)$') { $map[$Matches[1].ToLower()] = $Matches[2].Trim() } elseif ($part.Trim()) { $map['all'] = $part.Trim() } }
        $v = $null
        foreach ($k in @('https', 'http', 'all')) { if ($map[$k]) { $v = $map[$k]; break } }
        if (-not $v) { return $null }
    }
    if ($v -match '^socks') { return $null }
    if ($v -notmatch '^[a-z][a-z0-9+.\-]*://') { $v = 'http://' + $v }
    try { $u = [uri]$v; if (-not $u.Host) { return $null }; return ('{0}://{1}:{2}' -f $u.Scheme, $u.Host, $u.Port) } catch { return $null }
}

# Proxy servers named in a .pac auto-config file ("PROXY host:port")
function Get-PacProxies {
    param([string]$PacUrl)
    $list = @()
    if (-not $PacUrl) { return $list }
    try {
        $wc = New-Object System.Net.WebClient
        $wc.Proxy = $null                       # the .pac file sits on the internal network
        $wc.UseDefaultCredentials = $true
        $pac = $wc.DownloadString($PacUrl)
        foreach ($m in [regex]::Matches($pac, '(?i)\b(?:PROXY|HTTPS)\s+([A-Za-z0-9.\-]+:\d{2,5})')) { $list += $m.Groups[1].Value }
    }
    catch { Write-Log "  Could not read the auto-config file $PacUrl ($($_.Exception.Message))." WARN }
    return @($list | Select-Object -Unique | Select-Object -First 4)
}

function Get-ProxyCandidates {
    $c = New-Object System.Collections.ArrayList
    $add = {
        param([string]$Name, [string]$Uri)
        $u = if ($Uri -eq 'system') { 'system' } else { ConvertTo-ProxyUri $Uri }
        if ($u -and -not ($c | Where-Object { $_.Uri -eq $u })) { [void]$c.Add([pscustomobject]@{ Name = $Name; Uri = $u }) }
    }
    # 0. what you passed, then what worked last time
    if ($Proxy) { & $add '-Proxy parameter' $Proxy }
    $saved = Join-Path $DownloadRoot 'proxy-settings.json'
    if (Test-Path -LiteralPath $saved) {
        try { $s = Get-Content -LiteralPath $saved -Raw | ConvertFrom-Json; if ($s.Proxy) { & $add 'last working setting' ([string]$s.Proxy) } } catch { }
    }
    # 1. Windows / Edge / Chrome settings as Windows applies them (manual proxy or .pac)
    & $add 'Windows/Edge/Chrome proxy settings' 'system'
    try {
        $sys = [System.Net.WebRequest]::GetSystemWebProxy()
        $resolved = $sys.GetProxy([uri]$Script:ProxyTestUris[0])
        if ($resolved -and $resolved.AbsoluteUri -ne ([uri]$Script:ProxyTestUris[0]).AbsoluteUri) { & $add 'Windows proxy for oracle.com' $resolved.AbsoluteUri }
    } catch { }
    $pacs = @()
    foreach ($key in @('HKCU:\Software\Microsoft\Windows\CurrentVersion\Internet Settings',
                       'HKLM:\SOFTWARE\Policies\Microsoft\Windows\CurrentVersion\Internet Settings')) {
        $p = Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue
        if ($p.ProxyServer) { & $add 'Windows proxy setting' ([string]$p.ProxyServer) }
        if ($p.AutoConfigURL) { $pacs += [string]$p.AutoConfigURL }
    }
    # 2. Edge / Chrome group policy
    foreach ($key in @('HKLM:\SOFTWARE\Policies\Microsoft\Edge', 'HKCU:\SOFTWARE\Policies\Microsoft\Edge',
                       'HKLM:\SOFTWARE\Policies\Google\Chrome', 'HKCU:\SOFTWARE\Policies\Google\Chrome')) {
        $p = Get-ItemProperty -LiteralPath $key -ErrorAction SilentlyContinue
        if ($p.ProxyServer) { & $add ('{0} policy' -f $(if ($key -match 'Edge') { 'Edge' } else { 'Chrome' })) ([string]$p.ProxyServer) }
        if ($p.ProxyPacUrl) { $pacs += [string]$p.ProxyPacUrl }
    }
    # 3. Firefox (keeps its own settings)
    $ffRoot = Join-Path $env:APPDATA 'Mozilla\Firefox\Profiles'
    if (Test-Path -LiteralPath $ffRoot) {
        foreach ($prefs in @(Get-ChildItem -LiteralPath $ffRoot -Directory -ErrorAction SilentlyContinue | ForEach-Object { Join-Path $_.FullName 'prefs.js' } | Where-Object { Test-Path -LiteralPath $_ })) {
            $t = [string](Get-Content -LiteralPath $prefs -Raw -ErrorAction SilentlyContinue)
            $pref = { param($n) $m = [regex]::Match($t, 'user_pref\("network\.proxy\.' + [regex]::Escape($n) + '",\s*"?([^")]*)"?\);'); if ($m.Success) { $m.Groups[1].Value } else { '' } }
            $type = & $pref 'type'
            if ($type -eq '1') {
                foreach ($k in @('ssl', 'http')) { $h = & $pref $k; $pt = & $pref ($k + '_port'); if ($h -and $pt) { & $add "Firefox ($k)" ('{0}:{1}' -f $h, $pt) } }
            }
            elseif ($type -eq '2') { $u = & $pref 'autoconfig_url'; if ($u) { $pacs += $u } }
        }
    }
    # 4. proxies named in .pac files
    foreach ($pac in ($pacs | Select-Object -Unique)) { foreach ($px in (Get-PacProxies $pac)) { & $add 'auto-config (.pac) file' $px } }
    # 5. WinHTTP system proxy and environment
    try {
        $wh = (& "$env:SystemRoot\System32\netsh.exe" winhttp show proxy 2>$null) -join "`n"
        $m = [regex]::Match($wh, '(?im)^\s*Proxy Server\(s\)\s*:\s*(\S+)')
        if ($m.Success) { & $add 'WinHTTP system proxy' $m.Groups[1].Value }
    } catch { }
    foreach ($n in @('HTTPS_PROXY', 'HTTP_PROXY')) { $v = [Environment]::GetEnvironmentVariable($n); if ($v) { & $add "$n variable" $v } }
    return @($c)
}

function New-ProxyObject {
    param([string]$Uri, [string]$Auth, $Cred)
    $wp = if ($Uri -and $Uri -ne 'system') { New-Object System.Net.WebProxy($Uri, $true) } else { [System.Net.WebRequest]::GetSystemWebProxy() }
    if ($Cred) { $wp.Credentials = $Cred.GetNetworkCredential() }
    elseif ($Auth -eq 'windows') { $wp.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials }
    return $wp
}

# 'OK', 'AUTH' (proxy wants a login) or 'FAIL: reason'
function Test-WebAccess {
    param($WebProxy)
    $last = 'FAIL: no answer'
    foreach ($uri in $Script:ProxyTestUris) {
        $resp = $null
        try {
            $req = [System.Net.HttpWebRequest]::Create($uri)
            $req.Method = 'GET'; $req.AllowAutoRedirect = $false; $req.Timeout = 20000; $req.ReadWriteTimeout = 20000
            $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) WindowsPowerShell/5.1'
            $req.Proxy = $WebProxy
            $resp = $req.GetResponse()
            return 'OK'
        }
        catch {
            $ex = $_.Exception
            while ($ex -and -not ($ex -is [System.Net.WebException])) { $ex = $ex.InnerException }
            if ($ex -and $ex.Response) {
                $resp = $ex.Response
                $code = [int]$resp.StatusCode
                if ($code -eq 407) { return 'AUTH' }
                if ($code -lt 400) { return 'OK' }
                $last = "FAIL: HTTP $code from $uri"
            }
            else { $last = 'FAIL: ' + $(if ($ex) { $ex.Message } else { $_.Exception.Message }) }
        }
        finally { if ($resp) { try { $resp.Close() } catch { } } }
    }
    return $last
}

function Set-ProxyChoice {
    param([string]$Uri, [string]$Auth, $Cred, [string]$Name, [switch]$Fallback)
    $Script:ProxyUri          = if ($Uri -and $Uri -ne 'system') { $Uri } else { $null }
    $Script:ProxyCred         = $Cred
    $Script:ProxyDefaultCreds = ($Auth -eq 'windows')
    $Script:WebProxy          = New-ProxyObject -Uri $Uri -Auth $Auth -Cred $Cred
    [System.Net.WebRequest]::DefaultWebProxy = $Script:WebProxy
    $how = switch ($Auth) { 'windows' { ', proxy login: your Windows sign-in' } 'typed' { ', proxy login: the account you typed' } default { '' } }
    if ($Fallback) { return }     # nothing worked: keep the saved setting for next time
    $what = if ($Script:ProxyUri) { "proxy $($Script:ProxyUri) ($Name)" } else { 'Windows/Edge/Chrome proxy settings (or a direct connection)' }
    Write-Log "Internet access OK via $what$how." OK
    # remember what worked (never the password)
    try {
        [pscustomobject]@{ Proxy = $(if ($Script:ProxyUri) { $Script:ProxyUri } else { '' }); Auth = $Auth; Saved = (Get-Date).ToString('s') } |
            ConvertTo-Json | Set-Content -LiteralPath (Join-Path $DownloadRoot 'proxy-settings.json') -Encoding UTF8
    } catch { }
}

function Initialize-Proxy {
    Write-Log 'Checking internet access and the proxy used by your browser...' STEP
    $cands = @(Get-ProxyCandidates)
    $needLogin = @()
    foreach ($c in $cands) {
        $label = if ($c.Uri -eq 'system') { $c.Name } else { "$($c.Uri)  [$($c.Name)]" }
        $auths = if ($ProxyCredential) { @('typed') } elseif ($ProxyUseDefaultCredentials) { @('windows') } else { @('none', 'windows') }
        foreach ($a in $auths) {
            $r = Test-WebAccess (New-ProxyObject -Uri $c.Uri -Auth $a -Cred $(if ($a -eq 'typed') { $ProxyCredential } else { $null }))
            Write-Log ("  {0,-60} login={1,-8} -> {2}" -f $label, $a, $r)
            if ($r -eq 'OK') { Set-ProxyChoice -Uri $c.Uri -Auth $a -Cred $(if ($a -eq 'typed') { $ProxyCredential } else { $null }) -Name $c.Name; return $true }
            if ($r -ne 'AUTH') { break }                 # not a login problem - the next login type won't help
            if ($a -eq $auths[-1]) { $needLogin += $c }
        }
    }
    $interactive = [Environment]::UserInteractive -and -not $ProxyCredential
    # the proxy answers but refuses your Windows sign-in: ask for a proxy account
    foreach ($c in ($needLogin | Select-Object -First 1)) {
        if (-not $interactive) { break }
        $where = if ($c.Uri -eq 'system') { 'Your proxy' } else { "Proxy $($c.Uri)" }
        Write-Host ''
        Write-Host "  $where asks for a login and did not accept your Windows sign-in." -ForegroundColor Yellow
        for ($try = 1; $try -le 3; $try++) {
            $cred = $null
            try { $cred = Get-Credential -Message "$where - proxy user name (DOMAIN\user) and password" -UserName "$env:USERDOMAIN\$env:USERNAME" } catch { }
            if (-not $cred) { break }
            $r = Test-WebAccess (New-ProxyObject -Uri $c.Uri -Auth 'typed' -Cred $cred)
            if ($r -eq 'OK') { Set-ProxyChoice -Uri $c.Uri -Auth 'typed' -Cred $cred -Name $c.Name; return $true }
            Write-Log "  Proxy login failed ($r) - try $try of 3." WARN
        }
    }
    # nothing found or nothing worked: ask for the address shown in the browser
    if ($interactive) {
        Write-Host ''
        Write-Host '  No working proxy was found automatically.' -ForegroundColor Yellow
        Write-Host '  Find it in the browser:  Edge/Chrome: Settings > System > Open your computer''s proxy settings' -ForegroundColor Gray
        Write-Host '                           Firefox: Settings > General > Network Settings' -ForegroundColor Gray
        for ($try = 1; $try -le 3; $try++) {
            $in = Read-Host '  Proxy address (e.g. proxy.company.local:8080) or Enter to continue without internet'
            if ([string]::IsNullOrWhiteSpace($in)) { break }
            $u = ConvertTo-ProxyUri $in
            if (-not $u) { Write-Host '  Not a valid address.' -ForegroundColor Yellow; continue }
            foreach ($a in @('none', 'windows')) {
                $r = Test-WebAccess (New-ProxyObject -Uri $u -Auth $a)
                Write-Log ("  {0,-60} login={1,-8} -> {2}" -f $u, $a, $r)
                if ($r -eq 'OK') { Set-ProxyChoice -Uri $u -Auth $a -Name 'typed in'; return $true }
                if ($r -ne 'AUTH') { break }
            }
            if ($r -eq 'AUTH') {
                $cred = $null
                try { $cred = Get-Credential -Message "Proxy $u - user name (DOMAIN\user) and password" -UserName "$env:USERDOMAIN\$env:USERNAME" } catch { }
                if ($cred -and (Test-WebAccess (New-ProxyObject -Uri $u -Auth 'typed' -Cred $cred)) -eq 'OK') { Set-ProxyChoice -Uri $u -Auth 'typed' -Cred $cred -Name 'typed in'; return $true }
                Write-Log '  Proxy login failed.' WARN
            }
        }
    }
    Write-Log 'No internet access. Downloads will fail; importing files from the Drop folder still works.' ERROR
    Set-ProxyChoice -Uri 'system' -Auth 'windows' -Name 'fallback' -Fallback
    return $false
}
#endregion

function Invoke-Web {
    param([string]$Uri, [string]$Method = 'Get', $Body, [string]$OutFile)
    $ProgressPreference = 'SilentlyContinue'   # IWR's own progress bar makes downloads ~10x slower in PS 5.1
    $p = @{ Uri = $Uri; Method = $Method; UseBasicParsing = $true; TimeoutSec = 600; ErrorAction = 'Stop' }
    if ($null -ne $Body) { $p.Body = $Body }
    if ($OutFile)        { $p.OutFile = $OutFile }
    if ($Script:WebSession) { $p.WebSession = $Script:WebSession } else { $p.SessionVariable = 'newSession' }
    if ($Script:ProxyUri) {
        $p.Proxy = $Script:ProxyUri
        if ($Script:ProxyCred) { $p.ProxyCredential = $Script:ProxyCred } elseif ($Script:ProxyDefaultCreds) { $p.ProxyUseDefaultCredentials = $true }
    }
    $r = Invoke-WebRequest @p
    if (-not $Script:WebSession -and $newSession) { $Script:WebSession = $newSession }
    return $r
}

function ConvertFrom-HtmlText {
    param([string]$Html)
    if ([string]::IsNullOrEmpty($Html)) { return '' }
    $t = [regex]::Replace($Html, '<[^>]+>', ' ')
    $t = [System.Net.WebUtility]::HtmlDecode($t)
    return ([regex]::Replace($t, '\s+', ' ')).Trim()
}

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    return '{0:N0} KB' -f ($Bytes / 1KB)
}

function Save-VerifiedFile {
    param([string]$Url, [string]$Path, [string]$Sha1)
    if ($Sha1 -and (Test-Path -LiteralPath $Path)) {
        if ((Get-FileHash -LiteralPath $Path -Algorithm SHA1).Hash -eq $Sha1.ToUpper()) { return }
    }
    $part = "$Path.part"
    $candidates = @()
    if ($Url -like 'http://*') { $candidates += ('https://' + $Url.Substring(7)) }   # prefer TLS, fall back to the original URL
    $candidates += $Url

    Invoke-WithRetry -Activity "Download $(Split-Path $Path -Leaf)" -ScriptBlock {
        $lastError = $null
        foreach ($candidate in $candidates) {
            try {
                if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force }
                Invoke-Web -Uri $candidate -OutFile $part | Out-Null
                $lastError = $null
                break
            }
            catch { $lastError = $_ }
        }
        if ($lastError) { throw $lastError }
        if ($Sha1) {
            $h = (Get-FileHash -LiteralPath $part -Algorithm SHA1).Hash
            if ($h -ne $Sha1.ToUpper()) { throw "SHA1 mismatch (expected $Sha1, got $h)" }
        }
    } | Out-Null
    Move-Item -LiteralPath $part -Destination $Path -Force
}

function Save-LargeFile {
    param([string]$Url, [string]$Path, [string]$Sha1, [string]$Label)
    if ($Sha1 -and (Test-Path -LiteralPath $Path)) {
        if ((Get-FileHash -LiteralPath $Path -Algorithm SHA1).Hash -eq $Sha1.ToUpper()) { return }
    }
    $part = "$Path.part"
    $src  = if ($Url -like 'http://*') { 'https://' + $Url.Substring(7) } else { $Url }
    $job  = $null
    try {
        Import-Module BitsTransfer -ErrorAction Stop
        if (Test-Path -LiteralPath $part) { Remove-Item -LiteralPath $part -Force }
        $bits = @{ Source = $src; Destination = $part; Asynchronous = $true; DisplayName = 'OfficeWinPatchDownload'; Priority = 'Foreground'; ErrorAction = 'Stop' }
        if ($Script:ProxyUri) {
            $bits.ProxyUsage = 'Override'; $bits.ProxyList = @($Script:ProxyUri)
            if ($Script:ProxyCred) { $bits.ProxyCredential = $Script:ProxyCred; $bits.ProxyAuthentication = 'Negotiate' }
        }
        $job = Start-BitsTransfer @bits
        $transientSince = $null
        while ($job.JobState -in @('Queued', 'Connecting', 'Transferring', 'TransientError')) {
            if ($job.JobState -eq 'TransientError') {
                if (-not $transientSince) { $transientSince = Get-Date }
                elseif (((Get-Date) - $transientSince).TotalMinutes -gt 10) { throw "BITS transient error for 10 min: $($job.ErrorDescription)" }
            }
            else { $transientSince = $null }
            $tot = [double]$job.BytesTotal; $got = [double]$job.BytesTransferred
            if ($tot -gt 0 -and $tot -lt 1e15) {
                Write-Progress -Id 2 -ParentId 1 -Activity "Downloading $Label" -Status ('{0} of {1}' -f (Format-Size $got), (Format-Size $tot)) -PercentComplete ([int](100 * $got / $tot))
            }
            else { Write-Progress -Id 2 -ParentId 1 -Activity "Downloading $Label" -Status 'Connecting...' }
            Start-Sleep -Seconds 2
        }
        Write-Progress -Id 2 -Activity "Downloading $Label" -Completed
        if ($job.JobState -ne 'Transferred') { throw "BITS job ended in state $($job.JobState): $($job.ErrorDescription)" }
        Complete-BitsTransfer -BitsJob $job
        $job = $null
        if ($Sha1) {
            $h = (Get-FileHash -LiteralPath $part -Algorithm SHA1).Hash
            if ($h -ne $Sha1.ToUpper()) { throw "SHA1 mismatch (expected $Sha1, got $h)" }
        }
        Move-Item -LiteralPath $part -Destination $Path -Force
    }
    catch {
        if ($job) { try { Remove-BitsTransfer -BitsJob $job -ErrorAction SilentlyContinue } catch { } }
        Write-Log "  BITS download failed ($($_.Exception.Message)) - using direct download instead." WARN
        Save-VerifiedFile -Url $Url -Path $Path -Sha1 $Sha1
    }
}

function Test-MicrosoftSignature {
    param([string]$Path, [string]$Signer = 'Microsoft')
    try {
        $sig  = Get-AuthenticodeSignature -LiteralPath $Path
        $subj = if ($sig.SignerCertificate) { $sig.SignerCertificate.Subject } else { '' }
        return [pscustomobject]@{ Ok = ($sig.Status -eq 'Valid' -and $subj -match $Signer); Status = [string]$sig.Status; Subject = $subj }
    }
    catch { return [pscustomobject]@{ Ok = $false; Status = $_.Exception.Message; Subject = '' } }
}

function Resolve-DownloadTarget {
    param([string]$Url)
    $cur = $Url
    for ($hop = 0; $hop -lt 6; $hop++) {
        $req = [System.Net.HttpWebRequest]::Create($cur)
        $req.Method = 'GET'
        $req.AllowAutoRedirect = $false
        $req.Timeout = 60000
        $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) WindowsPowerShell/5.1'
        if ($Script:WebProxy) { $req.Proxy = $Script:WebProxy }
        $resp = $null
        try { $resp = $req.GetResponse() }
        catch [System.Net.WebException] { $resp = $_.Exception.Response }
        catch { $resp = $null }
        if (-not $resp) { return $null }
        $next = $null
        try {
            $code = [int]$resp.StatusCode
            if ($code -ge 300 -and $code -lt 400 -and $resp.Headers['Location']) {
                $next = ([uri]::new([uri]$cur, [string]$resp.Headers['Location'])).AbsoluteUri
            }
            elseif ($code -eq 200) {
                $name = $null
                $m = [regex]::Match([string]$resp.Headers['Content-Disposition'], 'filename\*?=(?:UTF-8'''')?"?([^";]+)"?', 'IgnoreCase')
                if ($m.Success) { $name = [uri]::UnescapeDataString($m.Groups[1].Value.Trim()) }
                if (-not $name) { $name = [uri]::UnescapeDataString((Split-Path ([uri]$cur).AbsolutePath -Leaf)) }
                return [pscustomobject]@{ Url = $cur; FileName = $name; Size = [int64]$resp.ContentLength }
            }
            else { return $null }
        }
        finally {
            try { $req.Abort() } catch { }     # never pull the body - only the headers are needed
            try { $resp.Close() } catch { }
        }
        $cur = $next
    }
    return $null
}

#endregion

#region ------------------------------------------------------------------ Java: version helpers
# rpmvercmp: compares RPM version or release strings segment by segment (numbers numerically,
# letters alphabetically, a number beats a letter, '~' sorts before everything).
function Compare-RpmPart {
    param([string]$A, [string]$B)
    if ($A -eq $B) { return 0 }
    $ta = @([regex]::Matches($A, '~|[0-9]+|[A-Za-z]+') | ForEach-Object { $_.Value })
    $tb = @([regex]::Matches($B, '~|[0-9]+|[A-Za-z]+') | ForEach-Object { $_.Value })
    $i = 0
    while ($true) {
        $ea = ($i -ge $ta.Count); $eb = ($i -ge $tb.Count)
        $x = if ($ea) { $null } else { $ta[$i] }
        $y = if ($eb) { $null } else { $tb[$i] }
        if ($x -eq '~' -or $y -eq '~') {
            if ($x -ne '~') { return 1 }
            if ($y -ne '~') { return -1 }
            $i++; continue
        }
        if ($ea -and $eb) { return 0 }
        if ($ea) { return -1 }
        if ($eb) { return 1 }
        $xn = ($x -match '^\d+$'); $yn = ($y -match '^\d+$')
        if ($xn -and -not $yn) { return 1 }
        if ($yn -and -not $xn) { return -1 }
        if ($xn) { $c = ([System.Numerics.BigInteger]::Parse($x)).CompareTo([System.Numerics.BigInteger]::Parse($y)) }
        else     { $c = [string]::CompareOrdinal($x, $y) }
        if ($c -ne 0) { return [math]::Sign($c) }
        $i++
    }
}

function Compare-RpmEvr {
    param([string]$V1, [string]$R1, [string]$V2, [string]$R2)
    $c = Compare-RpmPart $V1 $V2
    if ($c -ne 0) { return $c }
    return (Compare-RpmPart $R1 $R2)
}

# "name-version-release.arch.rpm" -> parts (name may contain dashes; version/release may not)
function Split-RpmFileName {
    param([string]$FileName)
    $m = [regex]::Match($FileName, '^(?<name>.+)-(?<ver>[^-]+)-(?<rel>[^-]+)\.(?<arch>[^.]+)\.rpm$')
    if (-not $m.Success) { return $null }
    return [pscustomobject]@{ Name = $m.Groups['name'].Value; Version = $m.Groups['ver'].Value; Release = $m.Groups['rel'].Value; Arch = $m.Groups['arch'].Value }
}
#endregion

#region ------------------------------------------------------------------ Java: classify a file
# Recognises Oracle, IBM and Red Hat Java packages by their published file names.
function Get-JavaFileInfo {
    param([string]$FileName)
    $n = $FileName

    # Oracle JDK / JRE / Server JRE, e.g. jdk-8u511-windows-x64.exe, jre-7u511-linux-x64.tar.gz
    $m = [regex]::Match($n, '^(?<prod>jdk|jre|server-jre)-(?<fam>7|8)u(?<upd>\d+)-(?<os>windows|linux)-(?<arch>x64|i586|amd64)(?:_bin)?\.(?<ext>exe|msi|rpm|tar\.gz)$', 'IgnoreCase')
    if ($m.Success) {
        $upd = [int]$m.Groups['upd'].Value
        return [pscustomobject]@{
            Vendor = 'Oracle'; Kind = ('oracle-' + $m.Groups['prod'].Value.ToLower()); Family = $m.Groups['fam'].Value
            Version = ('1.{0}.0_{1}' -f $m.Groups['fam'].Value, $upd); Key = ('{0:D5}' -f $upd)
            Os = $m.Groups['os'].Value.ToLower(); Arch = $(if ($m.Groups['arch'].Value -match '86') { 'x86' } else { 'x64' })
            Format = $m.Groups['ext'].Value.ToLower().Replace('tar.gz', 'tgz'); Signer = 'Oracle'; RpmName = ''; RpmVer = ''; RpmRel = ''; Target = ''
        }
    }
    # Oracle JDK / JRE 9 and later, e.g. jdk-21.0.13.1_windows-x64_bin.exe, jre-10.0.2_windows-x64_bin.exe
    $m = [regex]::Match($n, '^(?<prod>jdk|jre)-(?<ver>(?<fam>9|[1-9]\d)(?:\.\d+){0,4})_(?<os>windows|linux)-(?<arch>x64|aarch64)_bin\.(?<ext>exe|msi|zip|rpm|tar\.gz)$', 'IgnoreCase')
    if ($m.Success) {
        return [pscustomobject]@{
            Vendor = 'Oracle'; Kind = ('oracle-' + $m.Groups['prod'].Value.ToLower()); Family = $m.Groups['fam'].Value
            Version = $m.Groups['ver'].Value; Key = $m.Groups['ver'].Value
            Os = $m.Groups['os'].Value.ToLower(); Arch = $(if ($m.Groups['arch'].Value -eq 'aarch64') { 'arm64' } else { 'x64' })
            Format = $m.Groups['ext'].Value.ToLower().Replace('tar.gz', 'tgz'); Signer = 'Oracle'; RpmName = ''; RpmVer = ''; RpmRel = ''; Target = ''
        }
    }
    # IBM SDK / JRE archive, e.g. ibm-java-sdk-8.0-8.76-linux-x86_64.tgz
    $m = [regex]::Match($n, '^ibm-java-(?<prod>sdk|jre|sfj)-(?<fam>7\.0|7\.1|8\.0)-(?<sr>\d+)\.(?<fp>\d+)-(?<plat>linux|win|windows)-(?<arch>x86_64|i386|x86|amd64)(?:-archive)?\.(?<ext>tgz|tar\.gz|zip|exe)$', 'IgnoreCase')
    if ($m.Success) {
        $ver = '{0}.{1}.{2}' -f $m.Groups['fam'].Value, $m.Groups['sr'].Value, $m.Groups['fp'].Value
        return [pscustomobject]@{
            Vendor = 'IBM'; Kind = ('ibm-' + $m.Groups['prod'].Value.ToLower()); Family = $m.Groups['fam'].Value; Version = $ver; Key = $ver
            Os = $(if ($m.Groups['plat'].Value -match '^win') { 'windows' } else { 'linux' })
            Arch = $(if ($m.Groups['arch'].Value -match '86$|i386') { if ($m.Groups['arch'].Value -eq 'x86_64') { 'x64' } else { 'x86' } } else { 'x64' })
            Format = $m.Groups['ext'].Value.ToLower().Replace('tar.gz', 'tgz'); Signer = 'International Business Machines|IBM'; RpmName = ''; RpmVer = ''; RpmRel = ''; Target = ''
        }
    }
    # IBM RPM, e.g. ibm-java-x86_64-sdk-8.0-8.76.x86_64.rpm
    $m = [regex]::Match($n, '^(?<name>ibm-java-(?<arch>x86_64|i386)-(?<prod>sdk|jre))-(?<fam>7\.0|7\.1|8\.0)-(?<sr>\d+)\.(?<fp>\d+)\.(?:x86_64|i386|i686)\.rpm$', 'IgnoreCase')
    if ($m.Success) {
        $ver = '{0}.{1}.{2}' -f $m.Groups['fam'].Value, $m.Groups['sr'].Value, $m.Groups['fp'].Value
        $rp = Split-RpmFileName $n
        return [pscustomobject]@{
            Vendor = 'IBM'; Kind = ('ibm-' + $m.Groups['prod'].Value.ToLower()); Family = $m.Groups['fam'].Value; Version = $ver; Key = $ver
            Os = 'linux'; Arch = $(if ($m.Groups['arch'].Value -eq 'x86_64') { 'x64' } else { 'x86' }); Format = 'rpm'; Signer = ''
            RpmName = $m.Groups['name'].Value; RpmVer = $(if ($rp) { $rp.Version } else { '' }); RpmRel = $(if ($rp) { $rp.Release } else { '' }); Target = ''
        }
    }
    # Red Hat build of OpenJDK for Windows, e.g. java-17-openjdk-17.0.15.0.6-1.win.x86_64.msi
    $m = [regex]::Match($n, '^java-(?<fam>1\.8\.0|\d+)-openjdk-(?<ver>\d[\w.\-]*?)\.(?:redhat\.windows|windows\.redhat|win)\.(?<arch>x86_64|x86)\.(?<ext>msi|zip)$', 'IgnoreCase')
    if ($m.Success) {
        return [pscustomobject]@{
            Vendor = 'RedHat'; Kind = 'redhat-openjdk'; Family = $m.Groups['fam'].Value; Version = $m.Groups['ver'].Value; Key = $m.Groups['ver'].Value
            Os = 'windows'; Arch = $(if ($m.Groups['arch'].Value -eq 'x86_64') { 'x64' } else { 'x86' }); Format = $m.Groups['ext'].Value.ToLower()
            Signer = 'Red Hat'; RpmName = ''; RpmVer = ''; RpmRel = ''; Target = ''
        }
    }
    return $null
}
#endregion

#region ------------------------------------------------------------------ Java: manifest
$Script:Items = @{}   # RelativePath -> entry

function Import-JavaManifest {
    $path = Join-Path $DownloadRoot 'java-manifest.json'
    if (-not (Test-Path -LiteralPath $path)) { return }
    try {
        $m = Get-Content -LiteralPath $path -Raw -Encoding UTF8 | ConvertFrom-Json
        foreach ($e in @($m.Items)) {
            if ($e -and $e.RelativePath -and (Test-Path -LiteralPath (Join-Path $DownloadRoot $e.RelativePath))) { $Script:Items[[string]$e.RelativePath] = $e }
        }
        Write-Log ("Existing manifest: {0} file(s) already downloaded/imported." -f $Script:Items.Count)
    }
    catch { Write-Log "java-manifest.json unreadable ($($_.Exception.Message)) - a new one is written." WARN }
}

function Add-JavaItem {
    param($Info, [string]$RelativePath, [string]$Source)
    $full = Join-Path $DownloadRoot $RelativePath
    $e = [pscustomobject]@{
        Vendor = $Info.Vendor; Kind = $Info.Kind; Family = $Info.Family; Version = $Info.Version; Key = $Info.Key
        Os = $Info.Os; Arch = $Info.Arch; Format = $Info.Format; Target = $Info.Target
        RpmName = $Info.RpmName; RpmVer = $Info.RpmVer; RpmRel = $Info.RpmRel
        FileName = (Split-Path $full -Leaf); RelativePath = $RelativePath
        Sha256 = (Get-FileHash -LiteralPath $full -Algorithm SHA256).Hash; SizeBytes = (Get-Item -LiteralPath $full).Length
        Source = $Source; Added = (Get-Date).ToString('yyyy-MM-dd')
    }
    $Script:Items[$RelativePath] = $e
}

function Save-JavaManifest {
    $obj = [ordered]@{ SchemaVersion = 1; Generator = '1-Download-JavaPatches.ps1'; Generated = (Get-Date).ToString('s'); Items = @($Script:Items.Values | Sort-Object Vendor, Family, Os, Kind, Key) }
    $json = Join-Path $DownloadRoot 'java-manifest.json'
    $obj | ConvertTo-Json -Depth 4 | Set-Content -LiteralPath "$json.tmp" -Encoding UTF8
    Move-Item -LiteralPath "$json.tmp" -Destination $json -Force
    # Tab-separated copy for the Linux installer (no JSON parser needed there); paths with forward slashes
    $tsv = Join-Path $DownloadRoot 'java-manifest.tsv'
    $lines = @("#Vendor`tKind`tFamily`tVersion`tKey`tOs`tArch`tFormat`tTarget`tRpmName`tRpmVer`tRpmRel`tRelativePath`tSha256")
    foreach ($e in ($Script:Items.Values | Sort-Object Vendor, Family, Os, Kind, Key)) {
        # every column gets a value ('-' when empty): bash "read" with a tab IFS merges empty columns
        $cols = @($e.Vendor, $e.Kind, $e.Family, $e.Version, $e.Key, $e.Os, $e.Arch, $e.Format, $e.Target, $e.RpmName, $e.RpmVer, $e.RpmRel,
                  ([string]$e.RelativePath).Replace('\', '/'), $e.Sha256) | ForEach-Object { $v = ([string]$_).Trim(); if ($v) { $v } else { '-' } }
        $lines += ($cols -join "`t")
    }
    # Unix line endings so bash reads the fields cleanly
    [System.IO.File]::WriteAllText($tsv, (($lines -join "`n") + "`n"), (New-Object System.Text.UTF8Encoding($false)))
}
#endregion

#region ------------------------------------------------------------------ Java: Oracle Linux OpenJDK
function Get-OlOpenJdk {
    param([string]$Ol, [string[]]$Majors)
    $repo  = $Script:OlRepo[$Ol]
    $index = "$repo/index.html"
    Write-Log "Reading the Oracle Linux $Ol AppStream package list ($index)..." STEP
    $html = [string](Invoke-WithRetry -Activity "OL$Ol package list" -ScriptBlock { Invoke-Web -Uri $index }).Content
    $seen = @{}   # file name -> link (href) or $null when only the bare name is listed
    $cands = @()
    $rpmRx = 'java-(?:1\.8\.0|\d+)-openjdk[A-Za-z0-9._+\-]*?\.(?:x86_64|noarch)\.rpm'
    foreach ($m in [regex]::Matches($html, 'href="(?<href>[^"]*?' + $rpmRx + ')"')) {
        $href = [System.Net.WebUtility]::HtmlDecode($m.Groups['href'].Value)
        $file = Split-Path ([uri]::new([uri]$index, $href)).AbsolutePath -Leaf
        if (-not $seen.ContainsKey($file)) { $seen[$file] = $href }
    }
    foreach ($m in [regex]::Matches($html, '(?<![\w/.\-])(?<file>' + $rpmRx + ')')) {
        if (-not $seen.ContainsKey($m.Groups['file'].Value)) { $seen[$m.Groups['file'].Value] = $null }
    }
    foreach ($file in $seen.Keys) {
        $p = Split-RpmFileName $file
        if (-not $p) { continue }
        $nm = [regex]::Match($p.Name, '^java-(?<maj>1\.8\.0|\d+)-openjdk(?<suf>.*)$')
        if (-not $nm.Success) { continue }
        if ($Majors -notcontains $nm.Groups['maj'].Value) { continue }
        if ($nm.Groups['suf'].Value -notmatch $Script:OpenJdkKeep) { continue }   # no debug/fastdebug/portable builds
        $cands += [pscustomobject]@{ File = $file; Href = $seen[$file]; Name = $p.Name; Version = $p.Version; Release = $p.Release; Arch = $p.Arch; Major = $nm.Groups['maj'].Value }
    }
    # newest build of every package name
    $newest = @{}
    foreach ($c in $cands) {
        if (-not $newest.ContainsKey($c.Name) -or (Compare-RpmEvr $c.Version $c.Release $newest[$c.Name].Version $newest[$c.Name].Release) -gt 0) { $newest[$c.Name] = $c }
    }
    $list = @($newest.Values | Sort-Object Major, Name)
    Write-Log ("  {0} OpenJDK package file(s) listed; newest of each package: {1}" -f $cands.Count, $list.Count)
    foreach ($maj in $Majors) {
        $mainPkg = @($list | Where-Object { $_.Major -eq $maj -and $_.Name -eq "java-$maj-openjdk" })
        if ($mainPkg) { Write-Log ("    OpenJDK {0,-6} -> {1}-{2}" -f $maj, $mainPkg[0].Version, $mainPkg[0].Release) }
        else { Write-Log "    OpenJDK $maj is not in the Oracle Linux $Ol AppStream repository." WARN }
    }

    $n = 0
    foreach ($c in $list) {
        $n++
        $rel  = "Linux\OL$Ol\openjdk\$($c.File)"
        $dest = Join-Path $DownloadRoot $rel
        Write-Progress -Id 1 -Activity "OpenJDK for Oracle Linux $Ol" -Status "[$n/$($list.Count)] $($c.File)" -PercentComplete ([int](100 * ($n - 1) / [math]::Max(1, $list.Count)))
        if ($Script:Items.ContainsKey($rel)) { $Script:Stats.Skipped++; continue }
        try {
            $urls = @()
            if ($c.Href) { $urls += ([uri]::new([uri]$index, $c.Href)).AbsoluteUri }
            $urls += "$repo/getPackage/$($c.File)"
            $urls += "$repo/$($c.File)"
            $target = $null
            foreach ($u in ($urls | Select-Object -Unique)) {
                $t = Resolve-DownloadTarget $u
                if ($t -and $t.FileName -eq $c.File) { $target = $t; break }
            }
            if (-not $target) { throw "no download location answered for $($c.File)" }
            New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null
            Save-LargeFile -Url $target.Url -Path $dest -Sha1 $null -Label $c.File
            if ($target.Size -gt 0 -and (Get-Item -LiteralPath $dest).Length -ne $target.Size) { Remove-Item -LiteralPath $dest -Force; throw 'incomplete download' }
            $info = [pscustomobject]@{ Vendor = 'OracleLinux'; Kind = 'ol-openjdk-rpm'; Family = $c.Major; Version = "$($c.Version)-$($c.Release)"; Key = "$($c.Version)-$($c.Release)"
                Os = 'linux'; Arch = $(if ($c.Arch -eq 'noarch') { 'noarch' } else { 'x64' }); Format = 'rpm'; Target = "el$Ol"; RpmName = $c.Name; RpmVer = $c.Version; RpmRel = $c.Release }
            Add-JavaItem -Info $info -RelativePath $rel -Source $target.Url
            $Script:Stats.New++
            Write-Log "  [$n/$($list.Count)] OK  $($c.File)" OK
        }
        catch { $Script:Stats.Failed++; Write-Log "  [$n/$($list.Count)] FAILED $($c.File): $($_.Exception.Message)" ERROR }
    }
    Write-Progress -Id 1 -Activity "OpenJDK for Oracle Linux $Ol" -Completed
    Save-JavaManifest
}
#endregion

#region ------------------------------------------------------------------ Java: IBM Java 8 (Linux, public)
function Get-IbmJava8Linux {
    Write-Log "Looking up the newest IBM Java 8 on $Script:IbmBase ..." STEP
    $html = [string](Invoke-WithRetry -Activity 'IBM Java index' -ScriptBlock { Invoke-Web -Uri "$Script:IbmBase/" }).Content
    $vers = @([regex]::Matches($html, 'href="(8\.0\.\d+\.\d+)/"') | ForEach-Object { $_.Groups[1].Value } | Sort-Object { [version]$_ } -Unique)
    if (-not $vers) { throw "No 8.0.x folders found on $Script:IbmBase" }
    $files = @(); $ver = $null; $dirUrl = $null
    # newest first; a folder that exists but has no Linux x86_64 files yet is skipped
    foreach ($v in ($vers | Sort-Object { [version]$_ } -Descending)) {
        $dirUrl = "$Script:IbmBase/$v/linux/x86_64/"
        try { $list = [string](Invoke-WithRetry -Activity "IBM $v listing" -Attempts 2 -ScriptBlock { Invoke-Web -Uri $dirUrl }).Content }
        catch { continue }
        $files = @([regex]::Matches($list, 'href="(ibm-java-[^"/]+)"') | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
        if ($files) { $ver = $v; break }
    }
    if (-not $ver) { throw 'No IBM Java 8 Linux x86_64 build found.' }
    $want = if ($IncludeIbmSfj) { '^ibm-java-(sdk|jre|sfj)-|^ibm-java-x86_64-(sdk|jre)-' } else { '^ibm-java-(sdk|jre)-|^ibm-java-x86_64-(sdk|jre)-' }
    $files = @($files | Where-Object { $_ -match $want })
    Write-Log ("  Newest IBM Java 8: {0} - {1} file(s): {2}" -f $ver, $files.Count, ($files -join ', '))
    foreach ($f in $files) {
        $rel  = "Linux\IBM\Java8.0\$f"
        $dest = Join-Path $DownloadRoot $rel
        if ($f -like '*.sig') {
            if (-not (Test-Path -LiteralPath $dest)) { New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null; Save-VerifiedFile -Url "$dirUrl$f" -Path $dest -Sha1 $null }
            continue
        }
        if ($Script:Items.ContainsKey($rel)) { $Script:Stats.Skipped++; continue }
        try {
            $info = Get-JavaFileInfo $f
            if (-not $info) { throw "unrecognised IBM file name $f" }
            New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null
            Save-LargeFile -Url "$dirUrl$f" -Path $dest -Sha1 $null -Label $f
            Add-JavaItem -Info $info -RelativePath $rel -Source "$dirUrl$f"
            $Script:Stats.New++
            Write-Log "  OK  $f" OK
        }
        catch { $Script:Stats.Failed++; Write-Log "  FAILED $f : $($_.Exception.Message)" ERROR }
    }
    Save-JavaManifest
}
#endregion

#region ------------------------------------------------------------------ Java: Oracle latest + drop folder
function Get-OracleLatest {
    $latest = @{}
    foreach ($fam in @('8', '7')) {
        try {
            $html = [string](Invoke-WithRetry -Activity "Oracle Java $fam release notes" -Attempts 2 -ScriptBlock { Invoke-Web -Uri $Script:OracleRelNotes[$fam] }).Content
            $u = @([regex]::Matches($html, "(?<![\w])$($fam)u(\d{2,3})(?![\d])") | ForEach-Object { [int]$_.Groups[1].Value } | Sort-Object -Descending)
            if ($u) { $latest[$fam] = $u[0] }
        }
        catch { Write-Log "  Could not read the Oracle Java $fam release notes ($($_.Exception.Message))." WARN }
    }
    return $latest
}

# File name at the end of a redirect chain, even when the last server refuses a header-only request
function Get-RedirectFileName {
    param([string]$Url)
    $cur = $Url; $name = $null
    for ($hop = 0; $hop -lt 6; $hop++) {
        $resp = $null
        try {
            $req = [System.Net.HttpWebRequest]::Create($cur)
            $req.Method = 'GET'; $req.AllowAutoRedirect = $false; $req.Timeout = 60000
            $req.UserAgent = 'Mozilla/5.0 (Windows NT 10.0; Win64; x64) WindowsPowerShell/5.1'
            if ($Script:WebProxy) { $req.Proxy = $Script:WebProxy }
            try { $resp = $req.GetResponse() }
            catch { $ex = $_.Exception; while ($ex -and -not ($ex -is [System.Net.WebException])) { $ex = $ex.InnerException }; if ($ex) { $resp = $ex.Response } }
            if (-not $resp) { break }
            $code = [int]$resp.StatusCode
            if ($code -lt 300 -or $code -ge 400 -or -not $resp.Headers['Location']) { break }
            $cur = ([uri]::new([uri]$cur, [string]$resp.Headers['Location'])).AbsoluteUri
            $leaf = [uri]::UnescapeDataString((Split-Path ([uri]$cur).AbsolutePath -Leaf))
            if ($leaf -match '\.(exe|msi|rpm|gz|zip)$') { $name = $leaf }
        }
        finally { try { $req.Abort() } catch { }; if ($resp) { try { $resp.Close() } catch { } } }
    }
    return $name
}

# Oracle JRE 8 offline installers from java.com - public, no login. Only these file names are kept:
# jre-8uNNN-windows-x64.exe, jre-8uNNN-windows-i586.exe, jre-8uNNN-linux-x64.rpm, jre-8uNNN-linux-x64.tar.gz
function Get-OracleJre8Public {
    param([hashtable]$Latest)
    Write-Log "Oracle JRE 8 from java.com (public download, no login) ..." STEP
    Write-Log '  Licence: Oracle Technology Network licence - free for personal/development use; business use needs a Java SE Subscription.' WARN
    $html = [string](Invoke-WithRetry -Activity 'java.com download page' -ScriptBlock { Invoke-Web -Uri $Script:JavaComManual }).Content
    $vm = [regex]::Match($html, 'Version\s+8\s+Update\s+(\d+)')
    if ($vm.Success) { Write-Log "  java.com offers Version 8 Update $($vm.Groups[1].Value)" }
    $links = @([regex]::Matches($html, 'https?://[A-Za-z0-9.\-]*(?:oracle|java)\.com/webapps/download/AutoDL\?[^"''\s<>]*?BundleId=[A-Za-z0-9_]+') |
               ForEach-Object { [System.Net.WebUtility]::HtmlDecode($_.Value) } | Select-Object -Unique)
    if (-not $links) { throw "No download links found on $Script:JavaComManual (page layout changed?)" }
    $nameRx = '^jre-8u(?<upd>\d+)-(?:windows-(?:x64|i586)\.exe|linux-x64\.(?:rpm|tar\.gz))$'
    $found = 0
    foreach ($link in $links) {
        $t = Resolve-DownloadTarget $link          # follows the redirects, reads only the headers
        if (-not $t -or -not $t.FileName) {
            $n = Get-RedirectFileName $link        # download server refused the header check: take the name from the redirect
            if (-not $n) { Write-Log "  Could not resolve $link" WARN; continue }
            $t = [pscustomobject]@{ Url = $link; FileName = $n; Size = 0 }
        }
        $name = Split-Path $t.FileName -Leaf
        if ($name -notmatch $nameRx) { continue }  # online installer, macOS, Solaris, 32-bit Linux
        $found++
        $upd = [int]$Matches['upd']
        if ($Latest -and $Latest.ContainsKey('8') -and $upd -lt [int]$Latest['8']) {
            Write-Log "  java.com has 8u$upd; the newest Oracle release is 8u$($Latest['8']) (My Oracle Support only - use the Drop folder for it)." WARN
        }
        $info = Get-JavaFileInfo $name
        $rel  = "Oracle\Java8\$($info.Os)-$($info.Arch)\$name"
        $dest = Join-Path $DownloadRoot $rel
        if ($Script:Items.ContainsKey($rel) -and (Test-Path -LiteralPath $dest)) { $Script:Stats.Skipped++; Write-Log "  Already have $name"; continue }
        try {
            New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null
            Save-LargeFile -Url $t.Url -Path $dest -Sha1 $null -Label $name
            if ($t.Size -gt 0 -and (Get-Item -LiteralPath $dest).Length -ne $t.Size) { throw "size $((Get-Item -LiteralPath $dest).Length) instead of $($t.Size)" }
            # an HTML error page saved under the right name must not pass
            $fs = [System.IO.File]::OpenRead($dest); $head = New-Object byte[] 4; $null = $fs.Read($head, 0, 4); $fs.Close()
            $magic = ($head | ForEach-Object { '{0:X2}' -f $_ }) -join ''
            $okMagic = switch ($info.Format) { 'exe' { $magic.StartsWith('4D5A') } 'rpm' { $magic -eq 'EDABEEDB' } 'tgz' { $magic.StartsWith('1F8B') } default { $true } }
            if (-not $okMagic) { throw "the downloaded file is not a real $($info.Format) (starts with $magic) - probably an error page" }
            if ($info.Format -eq 'exe') {
                $sig = Test-MicrosoftSignature -Path $dest -Signer 'Oracle'
                if (-not $sig.Ok) { throw "signature check failed ($($sig.Status) $($sig.Subject))" }
                Write-Log "  Signature OK: $($sig.Subject)"
            }
            Add-JavaItem -Info $info -RelativePath $rel -Source $link
            $Script:Stats.New++
            Write-Log "  OK  $name" OK
        }
        catch {
            $Script:Stats.Failed++
            Remove-Item -LiteralPath $dest -Force -ErrorAction SilentlyContinue
            Write-Log "  FAILED $name : $($_.Exception.Message)" ERROR
        }
    }
    if (-not $found) { throw 'java.com links did not lead to the expected jre-8uNNN-windows/linux files (page layout changed?)' }
    Save-JavaManifest
}

# Version of an Oracle JDK 9+ Windows installer from its file properties, e.g. "25.0.5" or "21.0.13.1"
function Get-OracleExeVersion {
    param([string]$Path, [string]$Family)
    try { $vi = (Get-Item -LiteralPath $Path).VersionInfo } catch { return $null }
    foreach ($v in @($vi.ProductVersion, $vi.FileVersion)) {
        $m = [regex]::Match([string]$v, '^\s*(\d+)[.,]\s*(\d+)[.,]\s*(\d+)(?:[.,]\s*(\d+))?')
        if (-not $m.Success) { continue }
        if ($Family -and $m.Groups[1].Value -ne $Family) { continue }
        $parts = @($m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value)
        if ($m.Groups[4].Success -and $m.Groups[4].Value -ne '0') { $parts += $m.Groups[4].Value }
        return ($parts -join '.')
    }
    return $null
}

# Oracle's Java download page: which releases are free to download (NFTC, direct links) and the
# newest version of every family (also the login-only ones), e.g. 27 / 25 / 21 / 17 / 11 / 8u
function Get-OracleCurrentReleases {
    $r = [pscustomobject]@{ Nftc = @{}; Newest = @{} }
    try { $html = [string](Invoke-WithRetry -Activity 'Oracle Java downloads page' -Attempts 2 -ScriptBlock { Invoke-Web -Uri $Script:OracleDownloads }).Content }
    catch { Write-Log "  Could not read $Script:OracleDownloads ($($_.Exception.Message))." WARN; return $r }
    foreach ($m in [regex]::Matches($html, 'https://download\.oracle\.com/java/(?<maj>\d+)/latest/jdk-\k<maj>_windows-x64_bin\.exe(?![.\w])')) {
        $r.Nftc[$m.Groups['maj'].Value] = $m.Value
    }
    $vers = @()
    foreach ($m in [regex]::Matches($html, 'jdk-(?<ver>(?<maj>\d{2})\.\d+\.\d+(?:\.\d+)?)_windows-x64_bin')) { $vers += [pscustomobject]@{ Maj = $m.Groups['maj'].Value; Ver = $m.Groups['ver'].Value } }
    foreach ($m in [regex]::Matches($html, '(?:JDK|Java SE Development Kit)\s+(?<ver>(?<maj>\d{2})\.\d+\.\d+(?:\.\d+)?)')) { $vers += [pscustomobject]@{ Maj = $m.Groups['maj'].Value; Ver = $m.Groups['ver'].Value } }
    foreach ($g in ($vers | Group-Object Maj)) {
        $best = $null
        foreach ($v in $g.Group) { if (-not $best -or (Compare-JavaVersion $v.Ver $best) -gt 0) { $best = $v.Ver } }
        $r.Newest[$g.Name] = $best
    }
    return $r
}

# Numeric comparison of dotted versions: -1 / 0 / 1
function Compare-JavaVersion {
    param([string]$A, [string]$B)
    $na = @([regex]::Matches([string]$A, '\d+') | ForEach-Object { [int64]$_.Value })
    $nb = @([regex]::Matches([string]$B, '\d+') | ForEach-Object { [int64]$_.Value })
    for ($i = 0; $i -lt [math]::Max($na.Count, $nb.Count); $i++) {
        $x = if ($i -lt $na.Count) { $na[$i] } else { 0 }
        $y = if ($i -lt $nb.Count) { $nb[$i] } else { 0 }
        if ($x -ne $y) { return [math]::Sign($x - $y) }
    }
    return 0
}

# Oracle JDK releases under the free NFTC licence (currently 25 LTS and 27) - direct download, no login.
# Each file is checked against Oracle's published SHA-256 and Oracle's signature, then named with its real version.
function Get-OracleJdkNftc {
    param($Releases)
    if (-not $Releases.Nftc.Count) { Write-Log '  No free (NFTC) Oracle JDK download links found on the Oracle page.' WARN; return }
    Write-Log ("Oracle JDK {0} for Windows x64 (free NFTC licence, no login) ..." -f (($Releases.Nftc.Keys | Sort-Object { [int]$_ }) -join ' / ')) STEP
    foreach ($maj in ($Releases.Nftc.Keys | Sort-Object { [int]$_ })) {
        $url = $Releases.Nftc[$maj]
        $dir = Join-Path $DownloadRoot "Oracle\Java$maj\windows-x64"
        try {
            $sha = ([string](Invoke-WithRetry -Activity "SHA-256 for JDK $maj" -Attempts 3 -ScriptBlock { Invoke-Web -Uri "$url.sha256" }).Content).Trim()
            $sha = ([regex]::Match($sha, '[0-9A-Fa-f]{64}')).Value.ToUpper()
            if (-not $sha) { throw "Oracle's .sha256 file for JDK $maj is empty or unreadable" }
            $have = @($Script:Items.Values | Where-Object { $_.Vendor -eq 'Oracle' -and [string]$_.Family -eq $maj -and $_.Sha256 -eq $sha })
            if ($have -and (Test-Path -LiteralPath (Join-Path $DownloadRoot $have[0].RelativePath))) {
                $Script:Stats.Skipped++; Write-Log "  Already have Oracle JDK $($have[0].Version) ($($have[0].FileName))"; continue
            }
            New-Item -ItemType Directory -Path $dir -Force | Out-Null
            $tmp = Join-Path $dir "jdk-$($maj)_latest_windows-x64_bin.exe.download"
            Save-LargeFile -Url $url -Path $tmp -Sha1 $null -Label "Oracle JDK $maj"
            $got = (Get-FileHash -LiteralPath $tmp -Algorithm SHA256).Hash
            if ($got -ne $sha) { Remove-Item -LiteralPath $tmp -Force; throw "SHA-256 mismatch (Oracle says $sha, file is $got)" }
            $sig = Test-MicrosoftSignature -Path $tmp -Signer 'Oracle'
            if (-not $sig.Ok) { Remove-Item -LiteralPath $tmp -Force; throw "signature check failed ($($sig.Status) $($sig.Subject))" }
            $ver = Get-OracleExeVersion -Path $tmp -Family $maj
            if (-not $ver -and $Releases.Newest[$maj]) { $ver = $Releases.Newest[$maj] }
            if (-not $ver) { Remove-Item -LiteralPath $tmp -Force; throw 'could not tell the exact version of the download' }
            $name = "jdk-$($ver)_windows-x64_bin.exe"
            $dest = Join-Path $dir $name
            Move-Item -LiteralPath $tmp -Destination $dest -Force
            $info = Get-JavaFileInfo $name
            Add-JavaItem -Info $info -RelativePath "Oracle\Java$maj\windows-x64\$name" -Source $url
            $Script:Stats.New++
            Write-Log "  OK  $name  (SHA-256 matches Oracle's, signed by Oracle)" OK
        }
        catch { $Script:Stats.Failed++; Write-Log "  FAILED Oracle JDK $maj : $($_.Exception.Message)" ERROR }
    }
    Save-JavaManifest
}

function Import-DropFolder {
    param([hashtable]$OracleLatest, $Releases)
    $drop = Join-Path $DownloadRoot 'Drop'
    $files = @(Get-ChildItem -LiteralPath $drop -File -Recurse -ErrorAction SilentlyContinue | Where-Object { $_.FullName -notlike '*\_extracted\*' -and $_.Name -ne 'README_DROP.txt' })
    if (-not $files) { Write-Log "The Drop folder ($drop) is empty - nothing to import."; return }
    Write-Log ("Importing {0} file(s) from {1}" -f $files.Count, $drop) STEP
    $todo = @()
    foreach ($f in $files) {
        if ($f.Name -match '^p\d+_.+\.zip$') {
            # My Oracle Support patch zip: the installers are inside
            $ex = Join-Path $drop ('_extracted\' + $f.BaseName)
            if (-not (Test-Path -LiteralPath $ex)) {
                Write-Log "  Unpacking MOS patch $($f.Name)"
                try { Expand-Archive -LiteralPath $f.FullName -DestinationPath $ex -Force } catch { Write-Log "  Could not unpack $($f.Name): $($_.Exception.Message)" ERROR; continue }
            }
            $todo += @(Get-ChildItem -LiteralPath $ex -File -Recurse)
        }
        else { $todo += $f }
    }
    foreach ($f in $todo) {
        $info = Get-JavaFileInfo $f.Name
        if (-not $info) {
            if ($f.Name -notmatch '\.(txt|html?|xml|pdf|sig|sha\d*|md5)$') { Write-Log "  Not recognised (skipped): $($f.Name)" WARN }
            continue
        }
        $folder = switch ($info.Vendor) {
            'Oracle' { "Oracle\Java$($info.Family)\$($info.Os)-$($info.Arch)" }
            'IBM'    { "IBM\Java$($info.Family)\$($info.Os)-$($info.Arch)" }
            default  { "RedHat\OpenJDK$($info.Family)\$($info.Os)-$($info.Arch)" }
        }
        if ($info.Os -eq 'linux' -and $info.Vendor -eq 'IBM') { $folder = "Linux\IBM\Java$($info.Family)" }
        $rel  = Join-Path $folder $f.Name
        $dest = Join-Path $DownloadRoot $rel
        if ($Script:Items.ContainsKey($rel) -and (Get-Item -LiteralPath $dest).Length -eq $f.Length) { $Script:Stats.Skipped++; continue }
        # Windows installers must carry the vendor's valid signature
        if ($info.Format -in @('exe', 'msi')) {
            $sig = Test-MicrosoftSignature -Path $f.FullName -Signer $info.Signer
            if (-not $sig.Ok) { $Script:Stats.Failed++; Write-Log "  REJECTED $($f.Name): signature $($sig.Status), signer '$($sig.Subject)'" ERROR; continue }
        }
        # Oracle 9+ installer saved under the "latest" name (jdk-25_windows-x64_bin.exe): name it with its real version
        if ($info.Vendor -eq 'Oracle' -and $info.Version -notmatch '[._]') {
            $real = if ($info.Format -eq 'exe') { Get-OracleExeVersion -Path $f.FullName -Family $info.Family } else { $null }
            if (-not $real) { $Script:Stats.Failed++; Write-Log "  SKIPPED $($f.Name): the exact version is not in the name - download the versioned file (e.g. jdk-$($info.Family).0.x_windows-x64_bin.exe) or the .exe" WARN; continue }
            $newName = $f.Name -replace ('^(jdk|jre)-' + [regex]::Escape($info.Version) + '_'), ('${1}-' + $real + '_')
            $info = Get-JavaFileInfo $newName
            $rel = Join-Path $folder $newName; $dest = Join-Path $DownloadRoot $rel
            if ($Script:Items.ContainsKey($rel)) { $Script:Stats.Skipped++; continue }
        }
        New-Item -ItemType Directory -Path (Split-Path $dest -Parent) -Force | Out-Null
        Copy-Item -LiteralPath $f.FullName -Destination $dest -Force
        Add-JavaItem -Info $info -RelativePath $rel -Source 'drop'
        $Script:Stats.Imported++
        Write-Log ("  Imported {0,-8} {1,-16} {2,-10} {3}-{4}  {5}" -f $info.Vendor, $info.Kind, $info.Version, $info.Os, $info.Arch, $f.Name) OK
    }
    Save-JavaManifest

    # Judge: is what we hold for Oracle the newest update?
    foreach ($fam in @('8', '7')) {
        $have = @($Script:Items.Values | Where-Object { $_.Vendor -eq 'Oracle' -and [string]$_.Family -eq $fam })
        if (-not $have) { continue }
        $max = ($have | ForEach-Object { [int]$_.Key } | Measure-Object -Maximum).Maximum
        if ($OracleLatest -and $OracleLatest.ContainsKey($fam)) {
            if ($max -lt $OracleLatest[$fam]) { Write-Log ("Oracle Java {0}: you have {0}u{1}, the newest is {0}u{2} - download it (see the list above)." -f $fam, $max, $OracleLatest[$fam]) WARN }
            else { Write-Log ("Oracle Java {0}: {0}u{1} is the newest release." -f $fam, $max) OK }
        }
    }
    if ($Releases) {
        foreach ($fam in ($Releases.Newest.Keys | Sort-Object { [int]$_ })) {
            $have = @($Script:Items.Values | Where-Object { $_.Vendor -eq 'Oracle' -and [string]$_.Family -eq $fam -and $_.Os -eq 'windows' })
            if (-not $have) { continue }
            $max = $have[0].Version; foreach ($h in $have) { if ((Compare-JavaVersion $h.Version $max) -gt 0) { $max = $h.Version } }
            if ((Compare-JavaVersion $max $Releases.Newest[$fam]) -lt 0) { Write-Log ("Oracle JDK {0}: you have {1}, the newest is {2} - download it (see the list above)." -f $fam, $max, $Releases.Newest[$fam]) WARN }
            else { Write-Log ("Oracle JDK {0}: {1} is the newest release." -f $fam, $max) OK }
        }
    }
}

function Show-ManualList {
    param([hashtable]$OracleLatest, $Releases)
    Write-Host ''
    Write-Host '  -------- Files to download by hand (vendor login required) --------' -ForegroundColor White
    # Oracle JDK 11 / 17 / 21 (and any other family that is not free any more): OTN licence, Oracle login
    if ($Releases) {
        foreach ($fam in ($Releases.Newest.Keys | Where-Object { -not $Releases.Nftc.ContainsKey($_) -and $_ -notin $Script:OracleEolFamilies } | Sort-Object { [int]$_ } -Descending)) {
            $v = $Releases.Newest[$fam]
            Write-Host ("  Oracle JDK {0} - newest {1} - oracle.com Java downloads (Oracle login) or My Oracle Support:" -f $fam, $v)
            Write-Host ("      jdk-{0}_windows-x64_bin.exe   (or .msi)" -f $v)
        }
        if ($Releases.Nftc.Count) { Write-Host ("  Oracle JDK {0}: downloaded automatically (free NFTC licence)." -f (($Releases.Nftc.Keys | Sort-Object { [int]$_ }) -join ' / ')) -ForegroundColor Gray }
    }
    Write-Host '  Oracle Java 9 and 10: no fixes exist since 2018 (last were 9.0.4 and 10.0.2) - move those systems to 11, 17, 21 or 25.' -ForegroundColor Yellow
    foreach ($fam in @('8', '7')) {
        $u = if ($OracleLatest -and $OracleLatest.ContainsKey($fam)) { "$($fam)u$($OracleLatest[$fam])" } else { "$($fam)u<latest>" }
        $where = if ($fam -eq '7') { 'My Oracle Support only (Java 7 updates are restricted to Java SE subscribers)' } else { 'My Oracle Support, or oracle.com Java downloads/Java Archive with an Oracle account' }
        Write-Host ("  Oracle Java {0} - newest {1} - from {2}:" -f $fam, $u, $where)
        if ($fam -eq '8' -and -not $SkipJavaCom) {
            Write-Host  '      (the JRE 8 for Windows x64/x86 and Linux x64 is downloaded automatically from java.com)' -ForegroundColor Gray
            Write-Host ("      jdk-{0}-windows-x64.exe   jdk-{0}-windows-i586.exe   jdk-{0}-linux-x64.rpm   jdk-{0}-linux-x64.tar.gz   server-jre-{0}-linux-x64.tar.gz" -f $u)
        }
        else {
            Write-Host ("      jdk-{0}-windows-x64.exe   jre-{0}-windows-x64.exe   (and -windows-i586 for 32-bit)" -f $u)
            Write-Host ("      jdk-{0}-linux-x64.rpm     jdk-{0}-linux-x64.tar.gz   jre-{0}-linux-x64.rpm / .tar.gz   server-jre-{0}-linux-x64.tar.gz" -f $u)
        }
    }
    Write-Host '      MOS: Patches & Updates > search "Oracle JDK 8 Update" / "Oracle JRE 8 Update", or Doc ID 1414485.1 (Well Known Patches).'
    Write-Host '      MOS patch zips (p<number>_..._<platform>.zip) can be dropped as they are - they are unpacked automatically.'
    Write-Host '  IBM Java 7.1 (any OS) and IBM Java for Windows: IBM Fix Central / your IBM product (not public).'
    Write-Host '  Red Hat build of OpenJDK for Windows (.msi/.zip): Red Hat Customer Portal or developers.redhat.com.'
    Write-Host ("  Put them in: {0}" -f (Join-Path $DownloadRoot 'Drop')) -ForegroundColor Green
    Write-Host ''
}
#endregion

#region ------------------------------------------------------------------ main
$exitCode = 0
try {
    try { [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12 } catch { }
    $DownloadRoot = $DownloadRoot.TrimEnd('\')
    foreach ($d in @($DownloadRoot, (Join-Path $DownloadRoot 'Logs'), (Join-Path $DownloadRoot 'Drop'))) { New-Item -ItemType Directory -Path $d -Force | Out-Null }
    $Script:LogFile = Join-Path $DownloadRoot ('Logs\JavaDownload_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $dropReadme = Join-Path $DownloadRoot 'Drop\README_DROP.txt'
    if (-not (Test-Path -LiteralPath $dropReadme)) {
        Set-Content -LiteralPath $dropReadme -Encoding UTF8 -Value @(
            'Put Java installers here that need a vendor login, then run 1-Download-JavaPatches.ps1 again:',
            '  Oracle Java 7/8: jdk-8uNNN-windows-x64.exe, jre-8uNNN-windows-x64.exe, jdk-8uNNN-linux-x64.rpm, jdk-8uNNN-linux-x64.tar.gz, ...',
            '                   or the My Oracle Support patch zip (p<number>_..._<platform>.zip) as downloaded.',
            '  IBM Java 7.1 / IBM Java for Windows: ibm-java-sdk-7.1-5.NN-linux-x86_64.tgz, ...',
            '  Red Hat build of OpenJDK for Windows: java-1.8.0-openjdk-...windows...x86_64.msi',
            'The script checks names and signatures and copies them into the right folder with the manifest.')
    }

    Write-Host ''
    Write-Host '=====================================================================' -ForegroundColor Cyan
    Write-Host '   Java Patch Downloader (Oracle, IBM, OpenJDK)   (Step 1 of 2)' -ForegroundColor Cyan
    Write-Host '=====================================================================' -ForegroundColor Cyan
    Write-Log "Download folder : $DownloadRoot"
    Write-Log "Log file        : $Script:LogFile"
    Import-JavaManifest
    $Script:Stats = @{ New = 0; Skipped = 0; Failed = 0; Imported = 0 }

    $menu = @(
        [pscustomobject]@{ Id = 1; Name = 'OpenJDK for Oracle Linux 8 (x86_64) - java-*-openjdk RPMs'; How = 'automatic' }
        [pscustomobject]@{ Id = 2; Name = 'OpenJDK for Oracle Linux 9 (x86_64) - java-*-openjdk RPMs'; How = 'automatic' }
        [pscustomobject]@{ Id = 3; Name = 'IBM Java 8 for Linux x86_64 - SDK + JRE (.tgz and .rpm)'; How = 'automatic' }
        [pscustomobject]@{ Id = 4; Name = 'Oracle Java 7/8/11/17/21/25/27, IBM, Red Hat'; How = 'JRE 8 + JDK 25/27 automatic, rest via Drop' }
    )
    Write-Host ''
    foreach ($i in $menu) { Write-Host ('  {0}  {1,-62} {2}' -f $i.Id, $i.Name, $i.How) }
    Write-Host ''
    if ($Select) { $picked = @($Select | Where-Object { $_ -ge 1 -and $_ -le $menu.Count } | Sort-Object -Unique) }
    else { $picked = Read-MultiSelection -Prompt 'Select (e.g. 1,2,4 or A = all, Q = quit)' -Max $menu.Count }
    if (-not $picked -or $picked -contains -1) { Write-Log 'Nothing selected.' WARN; exit 0 }
    $null = Initialize-Proxy

    if (($picked -contains 1 -or $picked -contains 2) -and -not $OpenJdkMajors) {
        if ($Select) { $OpenJdkMajors = @('1.8.0', '11', '17', '21', '25') }
        else {
            $a = Read-Host '  OpenJDK major versions to download [1.8.0,11,17,21,25] (Enter = all)'
            $OpenJdkMajors = if ([string]::IsNullOrWhiteSpace($a)) { @('1.8.0', '11', '17', '21', '25') } else { @($a -split '[,;\s]+' | Where-Object { $_ } | ForEach-Object { if ($_ -eq '8') { '1.8.0' } else { $_ } }) }
        }
    }

    foreach ($id in $picked) {
        try {
            switch ($id) {
                1 { Get-OlOpenJdk -Ol '8' -Majors $OpenJdkMajors }
                2 { Get-OlOpenJdk -Ol '9' -Majors $OpenJdkMajors }
                3 { Get-IbmJava8Linux }
                4 {
                    Write-Log 'Checking the newest Oracle Java 7/8 updates (Oracle release notes)...' STEP
                    $latest = Get-OracleLatest
                    foreach ($k in $latest.Keys) { Write-Log ("  Newest Oracle Java {0}: {0}u{1}" -f $k, $latest[$k]) }
                    if (-not $SkipJavaCom) {
                        try { Get-OracleJre8Public -Latest $latest }
                        catch { $Script:Stats.Failed++; Write-Log "Oracle JRE 8 from java.com failed: $($_.Exception.Message)" ERROR }
                    }
                    $releases = Get-OracleCurrentReleases
                    foreach ($k in ($releases.Newest.Keys | Sort-Object { [int]$_ } -Descending)) {
                        $lic = if ($releases.Nftc.ContainsKey($k)) { 'free (NFTC) - automatic' } else { 'Oracle login (OTN)' }
                        Write-Log ("  Newest Oracle JDK {0}: {1}  [{2}]" -f $k, $releases.Newest[$k], $lic)
                    }
                    if (-not $SkipOracleJdk) { Get-OracleJdkNftc -Releases $releases }
                    Show-ManualList -OracleLatest $latest -Releases $releases
                    Import-DropFolder -OracleLatest $latest -Releases $releases
                }
            }
        }
        catch { $Script:Stats.Failed++; Write-Log "Item $id failed: $($_.Exception.Message)" ERROR }
    }

    Save-JavaManifest
    Write-Host ''
    Write-Log '===================== SUMMARY =====================' STEP
    Write-Log ("Downloaded {0}, imported {1}, already present {2}, failed {3}" -f $Script:Stats.New, $Script:Stats.Imported, $Script:Stats.Skipped, $Script:Stats.Failed)
    foreach ($g in ($Script:Items.Values | Group-Object Vendor, Family, Os | Sort-Object Name)) {
        $vers = ($g.Group | Select-Object -ExpandProperty Version -Unique | Sort-Object) -join ', '
        Write-Log ("  {0,-28} {1}" -f $g.Name, $vers)
    }
    Write-Log "Manifest: $(Join-Path $DownloadRoot 'java-manifest.json')  (+ java-manifest.tsv for Linux)"
    Write-Host '  NEXT: copy the whole folder to the share, then run 2-Install-JavaPatches.ps1 (Windows)' -ForegroundColor Green
    Write-Host '        or install-java-patches.sh (RHEL / Oracle Linux) on the servers.' -ForegroundColor Green
    if ($Script:Stats.Failed) { $exitCode = 1 }
}
catch {
    $exitCode = 1
    Write-Log "FATAL: $($_.Exception.Message)" ERROR
    if ($_.ScriptStackTrace) { Write-Log $_.ScriptStackTrace ERROR }
}
finally { Write-Progress -Id 1 -Activity 'Done' -Completed }
exit $exitCode
#endregion
