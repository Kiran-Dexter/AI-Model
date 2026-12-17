#Requires -Version 3.0
<#
.SYNOPSIS
    STEP 2 of 2 - Detect installed Windows + SQL Server + Office and install ONLY the updates
    this machine is missing, from a local folder or a password-protected \\server\share.

    Runs on Windows PowerShell 3.0 and later, so it works on a stock Windows Server 2012 (PS 3.0)
    and 2012 R2 (PS 4.0) as well as Windows 10/11 and Server 2019 (PS 5.1).

    SQL Server 2008 / 2008 R2 / 2012 / 2014: reads every instance (version, build, service pack,
    edition, language, cluster) from the registry, installs the newest Service Pack if an instance
    is behind, then the security update of the branch the instance is on (GDR or CU), with
    /AllInstances. SQL setup refuses to run while a reboot is pending, so SQL is patched FIRST
    and deferred to the next run when a reboot is needed in between.

    PostgreSQL 9.6 - 18 (EDB Windows installer): reads each installation from the registry and the
    real version from postgres.exe, and runs the newer EDB installer of the SAME major version over
    it (in-place patch: binaries replaced, data directory and settings kept, service restarted).

    Windows Server 2012 / 2012 R2: Security Monthly Quality Rollup, .NET rollup and SSU. The MSU
    is expanded and its .cab added with DISM, which works even with the Windows Update service
    disabled.

    Windows: reads build/UBR, edition, .NET version, ESU licence and the installed update list
    (component store + Installed Updates), then installs - in this order - the servicing stack,
    the newest cumulative update, the newest matching .NET Framework update, then Office.
    Windows updates are installed offline with DISM (works with the Windows Update service
    disabled). Windows 11 24H2 checkpoint MSUs are handled automatically.

.DESCRIPTION
    Run on the target machine (Windows 10 / Server 2019, hardened, no internet) as Administrator.

      1. Pre-flight checks (elevation, 64-bit host, language mode, pending reboot, MSI policies).
      2. Detects installed Office:
           - MSI Office 2010 / 2013 / 2016 (incl. Visio/Project) from the registry
             (Win32_Product is deliberately NOT used - it is slow and can trigger repairs).
           - Click-to-Run Office 2019 / LTSC 2021 / LTSC 2024 / Microsoft 365 Apps
             (version, channel, bitness, language).
      3. Asks where the patches are: local folder or UNC share. For a share it tries the current
         identity first; if access is denied it auto-detects the domain and prompts for
         credentials (DOMAIN\user pre-filled), with retry and clear error messages.
      4. Reads manifest.json written by Script 1 (falls back to scanning the folder) and works out
         which patches apply: right Office version + bitness + target ProductCodes actually
         installed, not already installed, not older than what is installed.
      5. Shows the plan; you install everything, pick items, or just export a report.
      6. Copies each needed file to a local staging folder first (the Windows Installer and
         Click-to-Run services run as SYSTEM and cannot use your share credentials), verifies
         the Microsoft signature, installs with progress, and logs everything.

    Logs + CSV report: C:\ProgramData\OfficePatching\Logs

.PARAMETER SourcePath
    Folder that contains manifest.json / MSI / C2R (local path or \\server\share\folder).
    If omitted you are asked.

.PARAMETER Mode
    Latest = newest applicable patch per Office component only (default, recommended; Office MSI
             patches are cumulative per component).
    All    = every applicable patch, oldest first.

.PARAMETER Unattended
    No prompts: installs everything needed. Combine with -SourcePath, -Credential, -ForceCloseApps.

.PARAMETER DryRun
    Detect + plan + report only. Nothing is installed.

.EXAMPLE
    .\2-Install-OfficePatches.ps1

.EXAMPLE
    .\2-Install-OfficePatches.ps1 -SourcePath \\fs01\Patches\OfficePatches -DryRun

.EXAMPLE
    .\2-Install-OfficePatches.ps1 -SourcePath D:\OfficePatches -Scope Windows,SQL
    Windows and SQL Server updates only (Scope: All | Windows | SQL | PostgreSQL | Office, one or more).

.EXAMPLE
    $c = Get-Credential CONTOSO\svc_patch
    .\2-Install-OfficePatches.ps1 -SourcePath \\fs01\Patches\OfficePatches -Credential $c -Unattended -ForceCloseApps

.NOTES
    Exit codes: 0 = success / nothing to do, 3010 = success but reboot required, 1 = one or more failures.
#>
[CmdletBinding()]
param(
    [string]       $SourcePath,
    [ValidateSet('All', 'Office', 'Windows', 'SQL', 'PostgreSQL')]
    [string[]]     $Scope,
    [switch]       $SkipOs,
    [switch]       $SkipDotNet,
    [switch]       $SkipSql,
    [switch]       $SkipPostgres,
    [ValidateRange(5, 240)]
    [int]          $PgTimeoutMinutes = 45,
    [string]       $PgInstallerOptions,
    [ValidateSet('Latest', 'All')]
    [string]       $Mode,
    [System.Management.Automation.PSCredential] $Credential,
    [string]       $StagePath = (Join-Path $env:ProgramData 'OfficePatching\Stage'),
    [string]       $LogPath   = (Join-Path $env:ProgramData 'OfficePatching\Logs'),
    [switch]       $Unattended,
    [switch]       $DryRun,
    [switch]       $ForceCloseApps,
    [switch]       $SkipMsi,
    [switch]       $SkipC2R,
    [switch]       $SkipSignatureCheck,
    [switch]       $KeepStage,
    [ValidateRange(10, 600)]
    [int]          $C2RTimeoutMinutes = 120,
    [ValidateRange(0, 60)]
    [int]          $MsiBusyRetries = 10
)

$ErrorActionPreference = 'Stop'
Set-StrictMode -Off

#region ------------------------------------------------------------------ constants / state
$Script:LogFile        = $null
$Script:MappedDrive    = $null
$Script:RebootRequired = $false
$Script:KeepStageForce = $false
$Script:Results        = @()
$Script:FullLanguage   = ($ExecutionContext.SessionState.LanguageMode -eq 'FullLanguage')

$Script:UninstallRoots = @(
    'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Uninstall',
    'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\Uninstall'
)
$Script:C2RConfigKey = 'HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration'
$Script:C2RPolicyKey = 'HKLM:\SOFTWARE\Policies\Microsoft\office\16.0\common\officeupdate'

# MSI products that Click-to-Run installs for integration - they are NOT MSI Office.
$Script:C2RHelperSkus = @('007E', '008C', '008F', '00DD')

$Script:C2RChannelMap = @{
    '492350f6-3a01-4f97-b9c0-c7c6ddf67d60' = 'Current'
    '55336b82-a18d-4dd6-b5f6-9e5095c314a6' = 'MonthlyEnterprise'
    '7ffbc6bf-bc32-4f92-8982-f9dd17fd3114' = 'SemiAnnual'
    'b8f9b850-328d-4355-9145-c59439a0c4cf' = 'SemiAnnualPreview'
    '64256afe-f5d9-4f86-8936-8840a6a4f5be' = 'CurrentPreview'
    '5440fd1f-7ecb-4221-8110-145efaa6372f' = 'BetaChannel'
    'f2e724c1-748f-4b47-8fb8-8e0d210e9208' = 'PerpetualVL2019'
    '5030841d-c919-4594-8d2d-84ae4f96e58e' = 'PerpetualVL2021'
    '7983bac0-e531-40cf-be00-fd24fe66619c' = 'PerpetualVL2024'
}
# Policy "updatebranch" names -> ODT channel names
$Script:PolicyBranchMap = @{
    'Current' = 'Current'; 'FirstReleaseCurrent' = 'CurrentPreview'; 'MonthlyEnterprise' = 'MonthlyEnterprise'
    'Deferred' = 'SemiAnnual'; 'FirstReleaseDeferred' = 'SemiAnnualPreview'; 'InsiderFast' = 'BetaChannel'
}

$Script:OfficeProcesses = @('WINWORD', 'EXCEL', 'POWERPNT', 'OUTLOOK', 'MSACCESS', 'MSPUB', 'ONENOTE', 'ONENOTEM',
    'VISIO', 'WINPROJ', 'LYNC', 'INFOPATH', 'GROOVE', 'MSOSYNC', 'SPDESIGN', 'CLVIEW', 'GRAPH', 'MSOUC', 'UcMapi', 'lynchtmlconv')
#endregion

#region ------------------------------------------------------------------ UI / logging helpers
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
    if ($Unattended) { return $Default }
    $suffix = if ($Default) { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $a = Read-Host "$Prompt $suffix"
        if ([string]::IsNullOrWhiteSpace($a)) { return $Default }
        if ($a.Trim() -match '^(y|yes)$') { return $true }
        if ($a.Trim() -match '^(n|no)$')  { return $false }
    }
}

function Read-Choice {
    param([string]$Prompt, [string[]]$Allowed, [string]$Default)
    while ($true) {
        $a = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($a) -and $Default) { return $Default.ToUpper() }
        $a = $a.Trim().ToUpper()
        if ($Allowed -contains $a) { return $a }
        Write-Host "  Please enter one of: $($Allowed -join ', ')" -ForegroundColor Yellow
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
        $sel = @(); $bad = $false
        foreach ($part in ($raw -split '[,;\s]+')) {
            if (-not $part) { continue }
            if ($part -match '^(\d+)-(\d+)$') {
                $a = [int]$Matches[1]; $b = [int]$Matches[2]
                if ($a -gt $b) { $t = $a; $a = $b; $b = $t }
                foreach ($n in $a..$b) { if ($n -ge 1 -and $n -le $Max) { $sel += $n } else { $bad = $true } }
            }
            elseif ($part -match '^\d+$') {
                $n = [int]$part
                if ($n -ge 1 -and $n -le $Max) { $sel += $n } else { $bad = $true }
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

function Format-Size {
    param([double]$Bytes)
    if ($Bytes -ge 1GB) { return '{0:N2} GB' -f ($Bytes / 1GB) }
    if ($Bytes -ge 1MB) { return '{0:N1} MB' -f ($Bytes / 1MB) }
    return '{0:N0} KB' -f ($Bytes / 1KB)
}

# SHA256 of a file. Get-FileHash only exists from PowerShell 4.0; Server 2012 has 3.0.
function Get-Sha256 {
    param([string]$Path)
    if (Get-Command -Name Get-FileHash -ErrorAction SilentlyContinue) { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash }
    $sha = $null; $fs = $null
    try {
        $sha = New-Object System.Security.Cryptography.SHA256Managed
        $fs  = New-Object System.IO.FileStream($Path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::Read)
        return ([BitConverter]::ToString($sha.ComputeHash($fs))).Replace('-', '')
    }
    finally { if ($fs) { $fs.Dispose() }; if ($sha) { $sha.Dispose() } }
}

# manifest.json is read once. PowerShell 3.0/4.0's ConvertFrom-Json stops at 2 MB, which a large
# manifest exceeds, so the .NET serializer with a raised limit is used as a fallback.
$Script:ManifestCache = $null
# Patch folders (folders with a manifest.json) below a share / folder, newest first.
# Stops descending at a patch folder: its own sub-folders (MSI, OS, SQL, C2R, PG) belong to it.
function Find-PatchRoots {
    param([string]$Root, [int]$MaxDepth = 5)
    $found = @()
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue(@($Root.TrimEnd('\'), 0))
    $seen = 0
    while ($queue.Count) {
        $e = $queue.Dequeue(); $dir = $e[0]; $depth = $e[1]
        $seen++
        if ($seen % 25 -eq 0) { Write-Progress -Id 3 -Activity 'Looking for patch folders (manifest.json)' -Status $dir }
        $mf = Join-Path $dir 'manifest.json'
        if ($depth -gt 0 -and (Test-Path -LiteralPath $mf)) {
            $created = $null
            try { $created = [datetime]((Get-Manifest -Root $dir).Generated) } catch { }
            if (-not $created) { $created = (Get-Item -LiteralPath $mf).LastWriteTime }
            $found += [pscustomobject]@{ Path = $dir; Created = $created }
            continue
        }
        if ($depth -ge $MaxDepth) { continue }
        foreach ($sub in @(Get-ChildItem -LiteralPath $dir -Directory -ErrorAction SilentlyContinue)) {
            if ($sub.Name -in @('MSI', 'OS', 'SQL', 'PG', 'C2R', 'Logs', 'Stage')) { continue }
            $queue.Enqueue(@($sub.FullName, ($depth + 1)))
        }
    }
    Write-Progress -Id 3 -Activity 'Looking for patch folders (manifest.json)' -Completed
    return @($found | Sort-Object Created -Descending)
}

function Get-Manifest {
    param([string]$Root)
    if ($Script:ManifestCache -and $Script:ManifestCache.Root -eq $Root) { return $Script:ManifestCache.Data }
    $path = Join-Path $Root 'manifest.json'
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $json = Get-Content -LiteralPath $path -Raw -Encoding UTF8
    $data = $null
    try { $data = $json | ConvertFrom-Json }
    catch {
        Write-Log "ConvertFrom-Json could not read manifest.json ($($_.Exception.Message)) - using the .NET JSON reader." WARN
        Add-Type -AssemblyName System.Web.Extensions
        $ser = New-Object System.Web.Script.Serialization.JavaScriptSerializer
        $ser.MaxJsonLength = [int]::MaxValue
        $data = $ser.DeserializeObject($json)
    }
    $Script:ManifestCache = @{ Root = $Root; Data = $data }
    return $data
}

function Get-RegValue {
    param([string]$Path, [string]$Name)
    try { return (Get-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction Stop).$Name } catch { return $null }
}

function Set-OrRemoveRegValue {
    param([string]$Path, [string]$Name, $Value)
    if ($null -eq $Value) { Remove-ItemProperty -LiteralPath $Path -Name $Name -ErrorAction SilentlyContinue }
    else { Set-ItemProperty -LiteralPath $Path -Name $Name -Value $Value }
}

function ConvertTo-Date {
    param($Value)
    if ($Value -is [datetime]) { return $Value }
    try { return [datetime]::ParseExact([string]$Value, 'yyyy-MM-dd', $null) } catch { }
    try { return [datetime]$Value } catch { return [datetime]'1900-01-01' }
}

# Start a process and show an elapsed-time progress bar until it exits. CLM-safe (no .NET method calls).
function Invoke-ProcessWithProgress {
    param([string]$FilePath, [string]$Arguments, [string]$Activity, [int]$TimeoutMinutes = 0)
    $p = Start-Process -FilePath $FilePath -ArgumentList $Arguments -PassThru -WindowStyle Hidden
    $null = $p.Handle   # caches the handle so ExitCode is available afterwards
    $start = Get-Date
    $spin = @('|', '/', '-', '\'); $k = 0
    while (-not $p.HasExited) {
        if ($TimeoutMinutes -gt 0 -and ((Get-Date) - $start).TotalMinutes -ge $TimeoutMinutes) {
            Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
            Write-Progress -Id 2 -Activity $Activity -Completed
            Write-Log "  $Activity did not finish within $TimeoutMinutes minutes - the process was stopped." ERROR
            return -1
        }
        Write-Progress -Id 2 -ParentId 1 -Activity $Activity -Status ('{0} working... {1:hh\:mm\:ss} elapsed' -f $spin[$k % 4], ((Get-Date) - $start))
        $k++
        Start-Sleep -Seconds 1
    }
    Wait-Process -Id $p.Id -ErrorAction SilentlyContinue
    Write-Progress -Id 2 -Activity $Activity -Completed
    return $p.ExitCode
}
#endregion

#region ------------------------------------------------------------------ system checks
function Test-IsAdmin {
    try {
        $id = [Security.Principal.WindowsIdentity]::GetCurrent()
        return (New-Object Security.Principal.WindowsPrincipal($id)).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    }
    catch {
        $ErrorActionPreference = 'Continue'
        $groups = & "$env:SystemRoot\System32\whoami.exe" /groups 2>$null
        return [bool]($groups -match 'S-1-16-12288|S-1-16-16384')   # High / System integrity
    }
}

function Get-OsDescription {
    $cv = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction SilentlyContinue
    $rel = if ($cv.DisplayVersion) { $cv.DisplayVersion } else { $cv.ReleaseId }
    return "$($cv.ProductName) $rel (build $($cv.CurrentBuild).$($cv.UBR))"
}

function Test-PendingReboot {
    foreach ($k in 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending',
                   'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired') {
        if (Test-Path -LiteralPath $k) { return $true }
    }
    if (Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager' 'PendingFileRenameOperations') { return $true }
    return $false
}

function Test-MsiPolicy {
    $k = 'HKLM:\SOFTWARE\Policies\Microsoft\Windows\Installer'
    $disableMsi   = Get-RegValue $k 'DisableMSI'
    $disablePatch = Get-RegValue $k 'DisablePatch'
    if ($disableMsi -eq 2)   { Write-Log 'Policy DisableMSI=2: Windows Installer is disabled on this machine. MSI patching will fail (exit 1625).' WARN }
    if ($disablePatch -eq 1) { Write-Log 'Policy DisablePatch=1: MSI patching is blocked by Group Policy (exit 1643). Ask the GPO owner for an exception.' WARN }
}
#endregion

#region ------------------------------------------------------------------ Office detection
function ConvertTo-SquishedGuid {
    param([string]$Guid)
    $g = $Guid.Trim('{', '}').Replace('-', '').ToUpper()
    if ($g.Length -ne 32) { return $null }
    $out = ''
    for ($i = 7; $i -ge 0; $i--)   { $out += $g[$i] }
    for ($i = 11; $i -ge 8; $i--)  { $out += $g[$i] }
    for ($i = 15; $i -ge 12; $i--) { $out += $g[$i] }
    for ($i = 16; $i -lt 32; $i += 2) { $out += "$($g[$i + 1])$($g[$i])" }
    return $out
}

function Get-InstalledOfficeMsi {
    $famMap = @{ '14' = '2010'; '15' = '2013'; '16' = '2016' }
    $seen = @{}
    $list = @()
    foreach ($root in $Script:UninstallRoots) {
        if (-not (Test-Path -LiteralPath $root)) { continue }
        foreach ($k in Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue) {
            $name = $k.PSChildName
            $m = [regex]::Match($name, '^\{90(1[456])0000-([0-9A-Fa-f]{4})-([0-9A-Fa-f]{4})-([01])000-[01]000000FF1CE\}$')
            if (-not $m.Success) { continue }
            $code = $name.ToUpper()
            if ($seen.ContainsKey($code)) { continue }
            $seen[$code] = $true
            $p = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
            $sku = $m.Groups[2].Value.ToUpper()
            $arch = 'x86'; if ($m.Groups[4].Value -eq '1') { $arch = 'x64' }
            $isHelper = ($Script:C2RHelperSkus -contains $sku) -or ([string]$p.DisplayName -match 'Click-to-Run')
            $list += [pscustomobject]@{
                ProductCode     = $code
                Family          = $famMap[$m.Groups[1].Value]
                Arch            = $arch
                Sku             = $sku
                DisplayName     = [string]$p.DisplayName
                Version         = [string]$p.DisplayVersion
                SystemComponent = ($p.SystemComponent -eq 1)
                IsC2RHelper     = $isHelper
            }
        }
    }
    return $list
}

function Get-InstalledMsiPatchState {
    $state = @{ Squished = @{}; KBs = @{} }
    $pk = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Installer\UserData\S-1-5-18\Patches'
    if (Test-Path -LiteralPath $pk) {
        foreach ($k in Get-ChildItem -LiteralPath $pk -ErrorAction SilentlyContinue) { $state.Squished[$k.PSChildName.ToUpper()] = $true }
    }
    foreach ($root in $Script:UninstallRoots) {
        foreach ($k in Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue) {
            if ($k.PSChildName -notmatch '0000000FF1CE\}_') { continue }   # Office MSI patch entries
            $dn = [string](Get-RegValue $k.PSPath 'DisplayName')
            $m = [regex]::Match($dn, 'KB(\d{6,8})')
            if ($m.Success) { $state.KBs[$m.Groups[1].Value] = $true }
        }
    }
    return $state
}

function Get-InstalledOfficeC2R {
    if (-not (Test-Path -LiteralPath $Script:C2RConfigKey)) { return $null }
    $c = Get-ItemProperty -LiteralPath $Script:C2RConfigKey -ErrorAction SilentlyContinue
    if (-not $c -or -not $c.VersionToReport) { return $null }

    $channel = $null; $channelSource = ''
    foreach ($pair in @(@('UpdateChannel', $c.UpdateChannel), @('CDNBaseUrl', $c.CDNBaseUrl))) {
        if (-not $pair[1]) { continue }
        $g = [regex]::Match([string]$pair[1], '[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}')
        if ($g.Success -and $Script:C2RChannelMap.ContainsKey($g.Value.ToLower())) {
            $channel = $Script:C2RChannelMap[$g.Value.ToLower()]; $channelSource = $pair[0]; break
        }
    }
    if (-not $channel) {
        $branch = Get-RegValue $Script:C2RPolicyKey 'updatebranch'
        if ($branch -and $Script:PolicyBranchMap.ContainsKey($branch)) { $channel = $Script:PolicyBranchMap[$branch]; $channelSource = 'Policy updatebranch' }
    }
    $arch = 'x86'; if ([string]$c.Platform -match '64') { $arch = 'x64' }
    $client = $null
    $candidates = @()
    if ($c.ClientFolder)          { $candidates += ('{0}\OfficeC2RClient.exe' -f ([string]$c.ClientFolder).TrimEnd('\')) }
    if ($env:CommonProgramW6432)  { $candidates += "$env:CommonProgramW6432\microsoft shared\ClickToRun\OfficeC2RClient.exe" }
    if ($env:CommonProgramFiles)  { $candidates += "$env:CommonProgramFiles\microsoft shared\ClickToRun\OfficeC2RClient.exe" }
    foreach ($candidate in $candidates) {
        if (Test-Path -LiteralPath $candidate) { $client = $candidate; break }
    }
    return [pscustomobject]@{
        Products      = [string]$c.ProductReleaseIds
        Version       = [string]$c.VersionToReport
        Arch          = $arch
        Channel       = $channel
        ChannelSource = $channelSource
        Culture       = ([string]$c.ClientCulture).ToLower()
        UpdatesEnabled = [string]$c.UpdatesEnabled
        UpdateUrl     = [string]$c.UpdateUrl
        ClientExe     = $client
    }
}
#endregion

#region ------------------------------------------------------------------ share / credentials
function Get-DomainContext {
    $ctx = [pscustomobject]@{ PartOfDomain = $false; DnsDomain = $null; NetBios = $null }
    try {
        $cs = Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop
        $ctx.PartOfDomain = [bool]$cs.PartOfDomain
        if ($cs.PartOfDomain) { $ctx.DnsDomain = [string]$cs.Domain }
    }
    catch {
        # WMI blocked on some hardened builds - fall back to the registry
        $d = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Services\Tcpip\Parameters' 'Domain'
        if ($d) { $ctx.PartOfDomain = $true; $ctx.DnsDomain = [string]$d }
    }
    if ($env:USERDOMAIN -and $env:USERDOMAIN -ne $env:COMPUTERNAME) { $ctx.NetBios = $env:USERDOMAIN }
    elseif ($ctx.DnsDomain) { $ctx.NetBios = ($ctx.DnsDomain.Split('.')[0]).ToUpper() }
    return $ctx
}

function Disconnect-ServerSession {
    param([string]$Server)
    $ErrorActionPreference = 'Continue'
    $lines = & "$env:SystemRoot\System32\net.exe" use 2>$null
    foreach ($l in $lines) {
        $m = [regex]::Match([string]$l, '(\\\\' + [regex]::Escape($Server) + '\\\S+)', 'IgnoreCase')
        if ($m.Success) {
            & "$env:SystemRoot\System32\net.exe" use $m.Groups[1].Value /delete /y 2>&1 | Out-Null
            Write-Log "  Disconnected $($m.Groups[1].Value)"
        }
    }
}

function Connect-PatchSource {
    param([string]$Path)
    $Path = $Path.Trim().Trim('"').TrimEnd('\')

    if ($Path -notmatch '^\\\\[^\\]+\\[^\\]+') {
        if (-not (Test-Path -LiteralPath $Path -PathType Container)) { throw "Local folder not found: $Path" }
        Write-Log "Using local patch folder: $Path" OK
        return $Path
    }

    $parts     = $Path.TrimStart('\').Split('\')
    $server    = $parts[0]
    $shareRoot = "\\$server\$($parts[1])"
    Write-Log "Network source $Path (server: $server, share: $shareRoot)"

    if (-not $Credential) {
        Write-Log 'Testing access with the current Windows identity...'
        if (Test-Path -LiteralPath $Path -ErrorAction SilentlyContinue) {
            Write-Log 'Share is accessible with the current identity - no credentials needed.' OK
            return $Path
        }
        Write-Log 'Current identity cannot read the share - credentials are required.' WARN
    }

    $ctx = Get-DomainContext
    if ($ctx.PartOfDomain) { Write-Log "Domain detected: $($ctx.DnsDomain)  (NetBIOS: $($ctx.NetBios))" OK }
    else { Write-Log 'This machine is in a WORKGROUP. Use SERVER\user or DOMAIN\user for the share account.' WARN }
    $defaultUser = if ($ctx.NetBios) { "$($ctx.NetBios)\$env:USERNAME" } else { "$server\" }

    $cred = $Credential
    $disconnectTried = $false
    for ($attempt = 1; $attempt -le 3; $attempt++) {
        if (-not $cred) {
            if ($Unattended) { throw "No access to $shareRoot and -Unattended was used without -Credential." }
            $cred = Get-Credential -UserName $defaultUser -Message "Credentials for $shareRoot  (attempt $attempt of 3)"
            if (-not $cred) { throw 'Credential prompt was cancelled.' }
        }
        if ($cred.UserName -notmatch '[\\@]' -and $ctx.NetBios) {
            $cred = New-Object System.Management.Automation.PSCredential("$($ctx.NetBios)\$($cred.UserName)", $cred.Password)
        }
        Write-Log "Connecting to $shareRoot as $($cred.UserName)..."
        try {
            if (Get-PSDrive -Name 'OfficePatchSrc' -ErrorAction SilentlyContinue) { Remove-PSDrive -Name 'OfficePatchSrc' -Force -ErrorAction SilentlyContinue }
            New-PSDrive -Name 'OfficePatchSrc' -PSProvider FileSystem -Root $shareRoot -Credential $cred -Scope Script -ErrorAction Stop | Out-Null
            $Script:MappedDrive = 'OfficePatchSrc'
            if (-not (Test-Path -LiteralPath $Path)) { throw "Connected to $shareRoot, but folder '$Path' does not exist or is not readable by $($cred.UserName)." }
            Write-Log "Connected to $shareRoot as $($cred.UserName)." OK
            return $Path
        }
        catch {
            $msg = $_.Exception.Message
            if ($msg -match '1219|multiple connections') {
                Write-Log "Windows already holds a connection to $server under another account (error 1219)." WARN
                if (-not $disconnectTried -and (Read-YesNo "  Disconnect existing connections to \\$server and retry?" $true)) {
                    Disconnect-ServerSession -Server $server
                    $disconnectTried = $true
                    $attempt--
                    continue
                }
                throw "Error 1219: close other connections to $server (net use) or use the same account."
            }
            elseif ($msg -match '1326|user name or password|logon failure|unknown user') { Write-Log 'Logon failure: user name or password is incorrect.' ERROR }
            elseif ($msg -match '1909|locked out')                                       { throw "Account $($cred.UserName) is locked out." }
            elseif ($msg -match '1311|logon servers')                                    { Write-Log 'No domain controller available to validate the logon (error 1311). Try SERVER\localuser.' ERROR }
            elseif ($msg -match '\b53\b|\b67\b|network path was not found|network name cannot be found') {
                throw "Cannot reach $shareRoot. Check the server name/DNS, that TCP 445 is open through the firewall, and the share name."
            }
            elseif ($msg -match 'denied')    { Write-Log "Access denied for $($cred.UserName) on $shareRoot." ERROR }
            else                              { Write-Log "Connection failed: $msg" ERROR }
            if ($Unattended) { throw "Could not connect to $shareRoot : $msg" }
            $cred = $null
        }
    }
    throw "Could not connect to $shareRoot after 3 attempts."
}
#endregion

#region ------------------------------------------------------------------ patch set
function Get-MspMetadata {
    param([string]$Path)
    if (-not $Script:FullLanguage) { return $null }
    $meta = [ordered]@{ PatchCode = $null; TargetProductCodes = @() }
    $installer = $null; $db = $null
    try {
        $installer = New-Object -ComObject WindowsInstaller.Installer
        $db = $installer.GetType().InvokeMember('OpenDatabase', 'InvokeMethod', $null, $installer, @($Path, 32))
        $si = $db.GetType().InvokeMember('SummaryInformation', 'GetProperty', $null, $db, @(0))
        $template = [string]$si.GetType().InvokeMember('Property', 'GetProperty', $null, $si, @(7))
        $revision = [string]$si.GetType().InvokeMember('Property', 'GetProperty', $null, $si, @(9))
        $g = [regex]::Match($revision, '\{[0-9A-Fa-f\-]{36}\}')
        if ($g.Success) { $meta.PatchCode = $g.Value.ToUpper() }
        $meta.TargetProductCodes = @([regex]::Matches($template, '\{[0-9A-Fa-f\-]{36}\}') | ForEach-Object { $_.Value.ToUpper() } | Select-Object -Unique)
    }
    catch { return $null }
    finally {
        foreach ($o in @($db, $installer)) { if ($o) { try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($o) } catch { } } }
    }
    return [pscustomobject]$meta
}

function Import-PatchSet {
    param([string]$Root)
    $entries = @()
    $manifestPath = Join-Path $Root 'manifest.json'
    if (Test-Path -LiteralPath $manifestPath) {
        Write-Log "Reading $manifestPath"
        try {
            $m = Get-Manifest -Root $Root
            foreach ($e in @($m.Msi)) {
                if (-not $e -or -not $e.RelativePath) { continue }
                $entries += [pscustomobject]@{
                    Family             = [string]$e.Family
                    Arch               = ([string]$e.Arch).ToLower()
                    KB                 = [string]$e.KB
                    Title              = [string]$e.Title
                    Component          = [string]$e.Component
                    Classification     = [string]$e.Classification
                    Date               = ConvertTo-Date $e.Date
                    PatchName          = ([string]$e.PatchName).ToLower()
                    RelativePath       = [string]$e.RelativePath
                    FullPath           = (Join-Path $Root ([string]$e.RelativePath))
                    SizeBytes          = [int64]$e.SizeBytes
                    PatchCode          = [string]$e.PatchCode
                    TargetProductCodes = @($e.TargetProductCodes | Where-Object { $_ })
                    MspSha256          = [string]$e.MspSha256
                }
            }
            Write-Log ("Manifest lists {0} MSI patch file(s) (generated {1}, range {2})." -f $entries.Count, $m.Generated, $m.DateRange) OK
            return $entries
        }
        catch {
            Write-Log "manifest.json could not be read ($($_.Exception.Message)) - scanning folders instead." WARN
            $entries = @()
        }
    }
    else { Write-Log 'No manifest.json found - scanning the folder for .msp files.' WARN }

    $scanRoot = Join-Path $Root 'MSI'
    if (-not (Test-Path -LiteralPath $scanRoot)) { $scanRoot = $Root }
    $files = @(Get-ChildItem -LiteralPath $scanRoot -Filter '*.msp' -File -Recurse -ErrorAction SilentlyContinue)
    if (-not $Script:FullLanguage) { Write-Log 'Constrained Language Mode: .msp metadata cannot be read - applicability will be decided by msiexec.' WARN }
    $i = 0
    foreach ($f in $files) {
        $i++
        Write-Progress -Id 1 -Activity 'Scanning patch folder' -Status $f.Name -PercentComplete ([int](100 * $i / $files.Count))
        $fam = $null; $arch = $null; $kb = ''
        $fm = [regex]::Match($f.FullName, 'Office(2010|2013|2016)\\(x86|x64)\\', 'IgnoreCase')
        if ($fm.Success) { $fam = $fm.Groups[1].Value; $arch = $fm.Groups[2].Value.ToLower() }
        $km = [regex]::Match($f.FullName, 'KB(\d{6,8})', 'IgnoreCase')
        if ($km.Success) { $kb = $km.Groups[1].Value }
        $meta = Get-MspMetadata $f.FullName
        if ((-not $fam -or -not $arch) -and $meta -and $meta.TargetProductCodes) {
            $tm = [regex]::Match($meta.TargetProductCodes[0], '^\{90(1[456])0000-[0-9A-F]{4}-[0-9A-F]{4}-([01])000')
            if ($tm.Success) {
                $fam = @{ '14' = '2010'; '15' = '2013'; '16' = '2016' }[$tm.Groups[1].Value]
                $arch = 'x86'; if ($tm.Groups[2].Value -eq '1') { $arch = 'x64' }
            }
        }
        if (-not $fam -or -not $arch) { Write-Log "  Skipping $($f.Name): cannot tell which Office version/bitness it is for (keep the MSI\Office20xx\x86|x64 folder layout)." WARN; continue }
        $rel = $f.FullName.Substring($Root.Length).TrimStart('\')
        $entries += [pscustomobject]@{
            Family = $fam; Arch = $arch; KB = $kb; Title = $f.Name; Component = ''; Classification = ''
            Date = $f.LastWriteTime; PatchName = $f.BaseName.ToLower(); RelativePath = $rel; FullPath = $f.FullName
            SizeBytes = $f.Length
            PatchCode = $(if ($meta) { $meta.PatchCode } else { '' })
            TargetProductCodes = $(if ($meta) { @($meta.TargetProductCodes) } else { @() })
            MspSha256 = ''
        }
    }
    Write-Progress -Id 1 -Activity 'Scanning patch folder' -Completed
    Write-Log ("Folder scan found {0} usable .msp file(s)." -f $entries.Count)
    return $entries
}

function Get-C2RSource {
    param([string]$Root)
    $out = @()
    $c2rRoot = Join-Path $Root 'C2R'
    if (-not (Test-Path -LiteralPath $c2rRoot)) { return $out }
    foreach ($ch in Get-ChildItem -LiteralPath $c2rRoot -Directory -ErrorAction SilentlyContinue) {
        foreach ($ar in Get-ChildItem -LiteralPath $ch.FullName -Directory -ErrorAction SilentlyContinue) {
            $data = Join-Path $ar.FullName 'Office\Data'
            if (-not (Test-Path -LiteralPath $data)) { continue }
            $vers = @(Get-ChildItem -LiteralPath $data -Directory -ErrorAction SilentlyContinue |
                Where-Object { $_.Name -match '^\d+\.\d+\.\d+\.\d+$' } | Sort-Object { [version]$_.Name } -Descending)
            if (-not $vers) { continue }
            $langs = @(Get-ChildItem -LiteralPath $vers[0].FullName -File -Filter 'stream.*.dat' -ErrorAction SilentlyContinue | ForEach-Object {
                if ($_.Name -match '^stream\.(x86|x64)\.([a-z]{2,3}-[a-z\-]+)\.dat$') { $Matches[2].ToLower() } } | Sort-Object -Unique)
            $size = (Get-ChildItem -LiteralPath $vers[0].FullName -File -Recurse -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
            $out += [pscustomobject]@{
                Channel = $ch.Name; Arch = $ar.Name.ToLower(); Version = $vers[0].Name
                Path = $ar.FullName; DataPath = $data; VersionPath = $vers[0].FullName
                Languages = $langs; SizeBytes = [int64]$size
            }
        }
    }
    return $out
}
#endregion

#region ------------------------------------------------------------------ planning
function New-MsiPlan {
    param($Entries, $Products, $PatchState, [string]$PlanMode)

    $realProducts = @($Products | Where-Object { -not $_.IsC2RHelper })
    $installedCodes = @{}
    foreach ($p in $realProducts) { $installedCodes[$p.ProductCode] = $true }
    $families = @{}
    foreach ($p in ($realProducts | Where-Object { -not $_.SystemComponent -and $_.DisplayName })) { $families["$($p.Family)|$($p.Arch)"] = $true }

    $plan = @()
    foreach ($e in $Entries) {
        if (-not $families.ContainsKey("$($e.Family)|$($e.Arch)")) { continue }
        $status = 'Needed'; $reason = ''
        $sq = $null; if ($e.PatchCode) { $sq = ConvertTo-SquishedGuid $e.PatchCode }

        if ($sq -and $PatchState.Squished.ContainsKey($sq)) { $status = 'Installed'; $reason = 'Patch already registered' }
        elseif (-not $e.PatchCode -and $e.KB -and $PatchState.KBs.ContainsKey($e.KB)) { $status = 'Installed'; $reason = "KB$($e.KB) already in Installed Updates" }
        elseif (@($e.TargetProductCodes).Count -gt 0) {
            $hit = $false
            foreach ($t in $e.TargetProductCodes) { if ($installedCodes.ContainsKey(([string]$t).ToUpper())) { $hit = $true; break } }
            if (-not $hit) { $status = 'NotApplicable'; $reason = 'Targets no installed Office product/language' }
        }
        $plan += [pscustomobject]@{
            Type = 'MSI'; KB = $e.KB; Component = $e.Component; Family = $e.Family; Arch = $e.Arch; Date = $e.Date
            PatchName = $e.PatchName; Title = $e.Title; RelativePath = $e.RelativePath; FullPath = $e.FullPath
            SizeBytes = $e.SizeBytes; PatchCode = $e.PatchCode; MspSha256 = $e.MspSha256; Status = $status; Reason = $reason
            GroupKey = '{0}|{1}|{2}' -f $e.Family, $e.Arch, $e.PatchName
        }
    }

    # Supersedence inside each component (msp name): Office MSI patches are cumulative per component
    foreach ($grp in ($plan | Group-Object GroupKey)) {
        $sorted = @($grp.Group | Sort-Object -Property @{ Expression = { $_.Date } }, @{ Expression = { [int64]('0' + $_.KB) } })
        $newestInstalled = $sorted | Where-Object { $_.Status -eq 'Installed' } | Select-Object -Last 1
        if ($newestInstalled) {
            foreach ($p in $sorted) {
                if ($p.Status -eq 'Needed' -and $p.Date -lt $newestInstalled.Date) {
                    $p.Status = 'Superseded'; $p.Reason = "Newer KB$($newestInstalled.KB) already installed"
                }
            }
        }
        if ($PlanMode -eq 'Latest') {
            $needed = @($sorted | Where-Object { $_.Status -eq 'Needed' })
            if ($needed.Count -gt 1) {
                $keep = $needed[$needed.Count - 1]
                for ($i = 0; $i -lt $needed.Count - 1; $i++) {
                    $needed[$i].Status = 'Superseded'; $needed[$i].Reason = "Replaced by newer KB$($keep.KB) in this run"
                }
            }
        }
    }

    foreach ($p in ($plan | Where-Object { $_.Status -eq 'Needed' })) {
        if (-not (Test-Path -LiteralPath $p.FullPath)) { $p.Status = 'MissingFile'; $p.Reason = "File not found: $($p.RelativePath)" }
    }
    return @($plan | Sort-Object -Property @{ Expression = { $_.Date } }, @{ Expression = { [int64]('0' + $_.KB) } })
}

function New-C2RPlan {
    param($Installed, $Sources)
    if (-not $Installed) { return $null }
    $plan = [pscustomobject]@{ Type = 'C2R'; Status = 'NoSource'; Reason = ''; Installed = $Installed; Source = $null }

    $match = @($Sources | Where-Object { $_.Channel -eq $Installed.Channel -and $_.Arch -eq $Installed.Arch })
    if ($match) { $plan.Source = $match[0] }
    elseif ($Sources) {
        Write-Log ("No downloaded C2R build matches the installed channel '{0}' ({1})." -f $Installed.Channel, $Installed.Arch) WARN
        $sameArch = @($Sources | Where-Object { $_.Arch -eq $Installed.Arch })
        if ($sameArch -and -not $Unattended) {
            Write-Host '  Available C2R builds with matching bitness:'
            for ($i = 0; $i -lt $sameArch.Count; $i++) { Write-Host ('    [{0}] {1} {2} build {3}' -f ($i + 1), $sameArch[$i].Channel, $sameArch[$i].Arch, $sameArch[$i].Version) }
            Write-Host '  WARNING: using a different channel MOVES this PC to that channel.' -ForegroundColor Yellow
            $a = Read-Host '  Number to use, or Enter to skip Click-to-Run'
            if ($a -match '^\d+$' -and [int]$a -ge 1 -and [int]$a -le $sameArch.Count) { $plan.Source = $sameArch[[int]$a - 1] }
        }
    }
    if (-not $plan.Source) {
        $plan.Reason = "No build for channel '$($Installed.Channel)' $($Installed.Arch) in the patch folder (expected C2R\$($Installed.Channel)\$($Installed.Arch))"
        return $plan
    }
    if (-not $Installed.ClientExe) { $plan.Status = 'Failed'; $plan.Reason = 'OfficeC2RClient.exe not found'; return $plan }

    if (([version]$plan.Source.Version) -gt ([version]$Installed.Version)) {
        $plan.Status = 'Needed'
        $plan.Reason = "$($Installed.Version) -> $($plan.Source.Version)"
        if ($Installed.Culture -and $plan.Source.Languages -and ($plan.Source.Languages -notcontains $Installed.Culture)) {
            Write-Log ("Installed language '{0}' is not in the downloaded build ({1}). The update may fail - re-download with that language." -f $Installed.Culture, ($plan.Source.Languages -join ',')) WARN
        }
    }
    else { $plan.Status = 'UpToDate'; $plan.Reason = "Installed $($Installed.Version) >= available $($plan.Source.Version)" }
    return $plan
}
#endregion

#region ------------------------------------------------------------------ execution
function Confirm-OfficeAppsClosed {
    while ($true) {
        $running = @(Get-Process -Name $Script:OfficeProcesses -ErrorAction SilentlyContinue)
        if (-not $running) { return $true }
        $names = ($running | Select-Object -ExpandProperty ProcessName -Unique) -join ', '
        Write-Log "Office applications are running: $names" WARN
        if ($ForceCloseApps) {
            Write-Log 'Closing them (-ForceCloseApps)...' WARN
            $running | Stop-Process -Force -ErrorAction SilentlyContinue
            Start-Sleep -Seconds 3
            continue
        }
        if ($Unattended) { Write-Log 'Unattended run without -ForceCloseApps: patches for open files may need a reboot to finish.' WARN; return $true }
        Write-Host '  [C] Close them now (UNSAVED WORK IS LOST)   [R] I closed them - check again   [I] Ignore and continue   [A] Abort'
        switch (Read-Choice -Prompt '  Choice' -Allowed @('C', 'R', 'I', 'A') -Default 'R') {
            'C' { $running | Stop-Process -Force -ErrorAction SilentlyContinue; Start-Sleep -Seconds 3 }
            'R' { }
            'I' { return $true }
            'A' { return $false }
        }
    }
}

function Copy-FileWithRetry {
    param([string]$Source, [string]$Destination)
    for ($n = 1; $n -le 3; $n++) {
        try {
            Copy-Item -LiteralPath $Source -Destination $Destination -Force -ErrorAction Stop
            return
        }
        catch {
            if ($n -eq 3) { throw "Copy failed after 3 attempts: $($_.Exception.Message)" }
            Write-Log "  Copy attempt $n failed ($($_.Exception.Message)) - retrying in 10 s" WARN
            Start-Sleep -Seconds 10
        }
    }
}

function Copy-Folder {
    param([string]$Source, [string]$Destination, [switch]$Recurse, [string]$Activity = 'Copying files', [string]$Filter = '*.*')
    $Source = $Source.TrimEnd('\'); $Destination = $Destination.TrimEnd('\')
    if (-not (Test-Path -LiteralPath $Destination)) { New-Item -ItemType Directory -Path $Destination -Force | Out-Null }
    $srcFiles = @(Get-ChildItem -LiteralPath $Source -File -Filter $Filter -Recurse:$Recurse -ErrorAction Stop)
    if (-not $srcFiles) { throw "No files matching '$Filter' in $Source" }
    $total = ($srcFiles | Measure-Object -Property Length -Sum).Sum
    if (-not $total) { $total = 1 }
    $robo = Join-Path $env:SystemRoot 'System32\robocopy.exe'

    if (Test-Path -LiteralPath $robo) {
        $rlog = Join-Path $LogPath ('robocopy_{0}.log' -f (Get-Date -Format 'yyyyMMdd_HHmmss'))
        $what = if ($Recurse) { '/E' } else { '"{0}"' -f $Filter }
        $argList = '"{0}" "{1}" {2} /Z /R:3 /W:10 /NP /NFL /NDL /XJ /LOG+:"{3}"' -f $Source, $Destination, $what, $rlog
        $p = Start-Process -FilePath $robo -ArgumentList $argList -PassThru -WindowStyle Hidden
        $null = $p.Handle
        while (-not $p.HasExited) {
            $done = (Get-ChildItem -LiteralPath $Destination -File -Filter $Filter -Recurse:$Recurse -ErrorAction SilentlyContinue | Measure-Object -Property Length -Sum).Sum
            $pct = [int](100 * $done / $total); if ($pct -gt 100) { $pct = 100 }
            Write-Progress -Id 2 -ParentId 1 -Activity $Activity -Status ('{0} of {1}' -f (Format-Size $done), (Format-Size $total)) -PercentComplete $pct
            Start-Sleep -Seconds 3
        }
        Wait-Process -Id $p.Id -ErrorAction SilentlyContinue
        Write-Progress -Id 2 -Activity $Activity -Completed
        if ($p.ExitCode -ge 8) { throw "robocopy failed (exit $($p.ExitCode)) - see $rlog" }
    }
    else {
        $srcRoot = (Get-Item -LiteralPath $Source).FullName.TrimEnd('\')
        $done = 0
        foreach ($f in $srcFiles) {
            $dst = Join-Path $Destination $f.FullName.Substring($srcRoot.Length).TrimStart('\')
            $dd = Split-Path -Path $dst -Parent
            if (-not (Test-Path -LiteralPath $dd)) { New-Item -ItemType Directory -Path $dd -Force | Out-Null }
            Write-Progress -Id 2 -ParentId 1 -Activity $Activity -Status $f.Name -PercentComplete ([int](100 * $done / $total))
            Copy-FileWithRetry -Source $f.FullName -Destination $dst
            $done += $f.Length
        }
        Write-Progress -Id 2 -Activity $Activity -Completed
    }
}

# Many catalog .msp files have no embedded signature (Microsoft signs the .cab they ship in).
# Script 1 verifies the signed .cab / catalog hash at download time and records the .msp SHA256
# in manifest.json, so an unsigned .msp is accepted only when it matches that recorded hash.
function Test-PatchSignature {
    param([string]$Path, [string]$ExpectedSha256, [string]$Signer = 'Microsoft')
    if ($SkipSignatureCheck) { return }
    $sig  = Get-AuthenticodeSignature -FilePath $Path
    $subj = if ($sig.SignerCertificate) { [string]$sig.SignerCertificate.Subject } else { '' }
    $st   = [string]$sig.Status
    if ($st -eq 'Valid' -and $subj -match $Signer) { Write-Log "  Signature: valid ($Signer)"; return }
    if ($st -eq 'HashMismatch') { throw 'Signature check FAILED (HashMismatch) - file is corrupt or has been modified.' }

    if ($ExpectedSha256) {
        $actual = Get-Sha256 -Path $Path
        if ($actual -ne $ExpectedSha256.ToUpper()) { throw "SHA256 does not match manifest.json (expected $ExpectedSha256, got $actual) - file is corrupt or has been modified." }
        Write-Log "  No embedded signature ($st); SHA256 matches the hash recorded when Script 1 verified the signed package."
        return
    }
    if ($st -eq 'NotSigned' -or $st -eq 'NotSupportedFileFormat') {
        throw "File has no embedded signature and manifest.json has no SHA256 for it. Re-run Script 1 (it refreshes the manifest), or use -SkipSignatureCheck if you trust the source."
    }
    if ($subj -match $Signer) { Write-Log "  Signature status '$st' (chain could not be fully verified offline) - signer is $Signer, continuing." WARN; return }
    throw "Signature check FAILED ($st, signer '$subj')."
}

function Get-MsiResultText {
    param([int]$Code)
    switch ($Code) {
        0    { return 'Success' }
        3010 { return 'Success - reboot required' }
        1641 { return 'Success - reboot initiated by installer' }
        1642 { return 'Not applicable (no target product, or already superseded)' }
        1618 { return 'Another installation is in progress' }
        1603 { return 'Fatal error during installation - see MSI log' }
        1612 { return 'Original Office install source needed (MSOCache missing) - see MSI log' }
        1619 { return 'Patch package could not be opened' }
        1625 { return 'Blocked by system policy (AppLocker / SRP / DisableMSI)' }
        1635 { return 'Patch package could not be opened (corrupt or inaccessible)' }
        1636 { return 'Patch package cannot be applied (invalid/unsupported)' }
        1638 { return 'Another version of this product is already installed' }
        1639 { return 'Invalid command line' }
        1643 { return 'Patch blocked by system policy (DisablePatch)' }
        1648 { return 'No valid patch sequence found' }
        default { return "Exit code $Code" }
    }
}

function Install-MsiPatch {
    param($Item)
    $kbTag = if ($Item.KB) { "KB$($Item.KB)" } else { 'KB?' }
    $label = "$kbTag $($Item.PatchName) (Office $($Item.Family) $($Item.Arch))"
    $res = [pscustomobject]@{ Type = 'MSI'; Item = $label; KB = $Item.KB; Status = 'Failed'; ExitCode = $null; Detail = ''; Log = '' }
    try {
        Write-Log "Staging $label" STEP
        $stageDir = Join-Path (Join-Path $StagePath 'MSI') (Split-Path -Path $Item.RelativePath -Parent)
        if (-not (Test-Path -LiteralPath $stageDir)) { New-Item -ItemType Directory -Path $stageDir -Force | Out-Null }
        $local = Join-Path $stageDir (Split-Path -Path $Item.FullPath -Leaf)
        Copy-FileWithRetry -Source $Item.FullPath -Destination $local
        Test-PatchSignature -Path $local -ExpectedSha256 $Item.MspSha256

        $log = Join-Path $LogPath ('MSI_{0}_{1}_{2}.log' -f $kbTag, $Item.PatchName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
        $res.Log = $log
        $argList = '/p "{0}" /qn /norestart REBOOT=ReallySuppress /l*v "{1}"' -f $local, $log
        Write-Log "  Installing: msiexec.exe $argList"
        $busy = 0
        while ($true) {
            $code = Invoke-ProcessWithProgress -FilePath (Join-Path $env:SystemRoot 'System32\msiexec.exe') -Arguments $argList -Activity "Installing $label"
            if ($code -eq 1618 -and $busy -lt $MsiBusyRetries) {
                $busy++
                Write-Log "  Windows Installer is busy (1618) - waiting 30 s (retry $busy/$MsiBusyRetries)" WARN
                Start-Sleep -Seconds 30
                continue
            }
            break
        }
        $res.ExitCode = $code
        $res.Detail   = Get-MsiResultText $code
        switch ($code) {
            0       { $res.Status = 'Installed' }
            3010    { $res.Status = 'Installed'; $Script:RebootRequired = $true }
            1641    { $res.Status = 'Installed'; $Script:RebootRequired = $true }
            1642    { $res.Status = 'NotApplicable' }
            default { $res.Status = 'Failed' }
        }
        $lvl = 'OK'; if ($res.Status -eq 'Failed') { $lvl = 'ERROR' } elseif ($res.Status -eq 'NotApplicable') { $lvl = 'WARN' }
        Write-Log "  Result: $($res.Status) - $($res.Detail)" $lvl
        if ($res.Status -eq 'Failed') { Write-Log "  MSI log: $log" ERROR }
    }
    catch {
        $res.Status = 'Failed'; $res.Detail = $_.Exception.Message
        Write-Log "  FAILED $label : $($_.Exception.Message)" ERROR
    }
    return $res
}

function Update-C2ROffice {
    param($Plan)
    $inst = $Plan.Installed; $src = $Plan.Source
    $res = [pscustomobject]@{ Type = 'C2R'; Item = "Click-to-Run $($src.Channel) $($inst.Arch): $($inst.Version) -> $($src.Version)"
        KB = ''; Status = 'Failed'; ExitCode = $null; Detail = ''; Log = '' }
    $backup = $null
    try {
        $stageRoot = Join-Path $StagePath ('C2R\{0}\{1}' -f $src.Channel, $src.Arch)
        $stageData = Join-Path $stageRoot 'Office\Data'
        Write-Log ("Staging Click-to-Run build {0} ({1}) to {2}" -f $src.Version, (Format-Size $src.SizeBytes), $stageRoot) STEP
        Copy-Folder -Source $src.DataPath -Destination $stageData -Activity 'Copying C2R version descriptors'
        Copy-Folder -Source $src.VersionPath -Destination (Join-Path $stageData $src.Version) -Recurse -Activity "Copying C2R build $($src.Version)"
        $vcab = if ($src.Arch -eq 'x64') { 'v64.cab' } else { 'v32.cab' }
        if (-not (Test-Path -LiteralPath (Join-Path $stageData $vcab))) { throw "$vcab is missing from the build - the download looks incomplete. Re-run Script 1." }

        $backup = @{
            UpdateUrl   = Get-RegValue $Script:C2RConfigKey 'UpdateUrl'
            PolPath     = Get-RegValue $Script:C2RPolicyKey 'updatepath'
            PolTarget   = Get-RegValue $Script:C2RPolicyKey 'updatetargetversion'
        }
        Write-Log "  Pointing Click-to-Run at the local staged build (original UpdateUrl: '$($backup.UpdateUrl)')"
        Set-ItemProperty -LiteralPath $Script:C2RConfigKey -Name 'UpdateUrl' -Value $stageRoot
        if ($null -ne $backup.PolPath)   { Write-Log '  Temporarily overriding GPO updatepath (restored afterwards)' WARN; Set-ItemProperty -LiteralPath $Script:C2RPolicyKey -Name 'updatepath' -Value $stageRoot }
        if ($null -ne $backup.PolTarget) { Write-Log '  Temporarily overriding GPO updatetargetversion (restored afterwards)' WARN; Set-ItemProperty -LiteralPath $Script:C2RPolicyKey -Name 'updatetargetversion' -Value $src.Version }

        $argStr = "/update user updatetoversion=$($src.Version) displaylevel=false forceappshutdown=true updatepromptuser=false"
        Write-Log "  Running: `"$($inst.ClientExe)`" $argStr" STEP
        Start-Process -FilePath $inst.ClientExe -ArgumentList $argStr -WindowStyle Hidden | Out-Null

        $target   = [version]$src.Version
        $start    = Get-Date
        $deadline = $start.AddMinutes($C2RTimeoutMinutes)
        $finished = $false
        while ((Get-Date) -lt $deadline) {
            Start-Sleep -Seconds 10
            $cur = [string](Get-RegValue $Script:C2RConfigKey 'VersionToReport')
            Write-Progress -Id 2 -ParentId 1 -Activity "Click-to-Run update to $($src.Version)" -Status ('Installed now: {0}  |  elapsed {1:hh\:mm\:ss}  |  timeout {2} min' -f $cur, ((Get-Date) - $start), $C2RTimeoutMinutes)
            if ($cur -and ([version]$cur -ge $target)) { $finished = $true; break }
        }
        Write-Progress -Id 2 -Activity 'Click-to-Run update' -Completed
        if ($finished) {
            $res.Status = 'Installed'; $res.Detail = "Now at $([string](Get-RegValue $Script:C2RConfigKey 'VersionToReport'))"
            Write-Log "  Click-to-Run updated: $($res.Detail)" OK
        }
        else {
            $res.Status = 'Timeout'
            $res.Detail = "Version did not reach $($src.Version) within $C2RTimeoutMinutes min. Check $env:windir\Temp\$env:COMPUTERNAME-*.log"
            $Script:KeepStageForce = $true   # update may still be running and needs the staged files
            Write-Log "  $($res.Detail)" ERROR
        }
    }
    catch {
        $res.Status = 'Failed'; $res.Detail = $_.Exception.Message
        Write-Log "  FAILED Click-to-Run update: $($_.Exception.Message)" ERROR
    }
    finally {
        if ($backup -and -not $Script:KeepStageForce) {
            Set-OrRemoveRegValue -Path $Script:C2RConfigKey -Name 'UpdateUrl' -Value $backup.UpdateUrl
            if ($null -ne $backup.PolPath)   { Set-ItemProperty -LiteralPath $Script:C2RPolicyKey -Name 'updatepath' -Value $backup.PolPath }
            if ($null -ne $backup.PolTarget) { Set-ItemProperty -LiteralPath $Script:C2RPolicyKey -Name 'updatetargetversion' -Value $backup.PolTarget }
            Write-Log '  Original Click-to-Run update settings restored.'
        }
        elseif ($backup) {
            Write-Log "  UpdateUrl left pointing at $StagePath because the update may still be running. Restore it to '$($backup.UpdateUrl)' afterwards." WARN
        }
    }
    return $res
}
#endregion

#region ------------------------------------------------------------------ Windows: detection
$Script:FamilyNames = @{
    'W11_24H2' = 'Windows 11 24H2/25H2'; 'W11_23H2' = 'Windows 11 22H2/23H2'; 'W10_22H2' = 'Windows 10 22H2'
    'W10_21H2' = 'Windows 10 21H2 / LTSC 2021'; 'WS2019' = 'Windows Server 2019 / LTSC 2019 (1809)'
    'WS2012R2' = 'Windows Server 2012 R2'; 'WS2012' = 'Windows Server 2012'
}
# Last month that needs no ESU licence, per family that has an ESU programme
$Script:PublicEnd = @{
    'W10_22H2' = [datetime]'2025-10-31'
    'WS2012R2' = [datetime]'2023-10-31'
    'WS2012'   = [datetime]'2023-10-31'
}
$Script:CbsPackages    = 'HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\Packages'
$Script:TiWasDisabled  = $false

function Get-OsInfo {
    $cv    = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion'
    $build = [int]$cv.CurrentBuild
    $ubr   = [int]$cv.UBR
    $arch  = switch ($env:PROCESSOR_ARCHITECTURE) { 'AMD64' { 'x64' } 'ARM64' { 'arm64' } 'x86' { 'x86' } default { ([string]$env:PROCESSOR_ARCHITECTURE).ToLower() } }
    $family = $null
    if     ($build -eq 17763)                       { $family = 'WS2019' }
    elseif ($build -eq 19044)                       { $family = 'W10_21H2' }
    elseif ($build -eq 19045)                       { $family = 'W10_22H2' }
    elseif ($build -eq 22621 -or $build -eq 22631)  { $family = 'W11_23H2' }
    elseif ($build -eq 26100 -or $build -eq 26200)  { $family = 'W11_24H2' }
    else {
        # 9600 / 9200 are also Windows 8.1 / 8, which get different updates - servers only
        $isServer = ([string]$cv.InstallationType -match 'Server') -or ([string]$cv.ProductName -match 'Server')
        if     ($build -eq 9600 -and $isServer) { $family = 'WS2012R2' }
        elseif ($build -eq 9200 -and $isServer) { $family = 'WS2012' }
    }
    $name = [string]$cv.ProductName
    if ($build -ge 22000) { $name = $name -replace 'Windows 10', 'Windows 11' }   # registry still says "Windows 10" on Windows 11
    $rel = if ($cv.DisplayVersion) { [string]$cv.DisplayVersion } else { [string]$cv.ReleaseId }
    return [pscustomobject]@{
        Name = $name; Release = $rel; Edition = [string]$cv.EditionID; InstallationType = [string]$cv.InstallationType
        Build = $build; Ubr = $ubr; FullBuild = $(if ($build -ge 10240) { "$build.$ubr" } else { "$build" }); Arch = $arch; Family = $family
    }
}

function Get-DotNetVersion {
    $rel = Get-RegValue 'HKLM:\SOFTWARE\Microsoft\NET Framework Setup\NDP\v4\Full' 'Release'
    if (-not $rel) { return $null }
    $rel = [int]$rel
    if ($rel -ge 533320) { return '4.8.1' }
    if ($rel -ge 528040) { return '4.8' }
    if ($rel -ge 394802) { return '4.7.2' }   # 4.6.2 - 4.7.2 are serviced by the same update package
    return 'older'
}

# $true = active ESU licence, $false = none, $null = could not check (WMI blocked)
function Test-EsuLicence {
    try {
        $p = @(Get-CimInstance -ClassName SoftwareLicensingProduct -Filter "LicenseStatus = 1 AND Name LIKE '%ESU%'" -ErrorAction Stop)
        return ($p.Count -gt 0)
    }
    catch { return $null }
}

function Get-InstalledOsUpdateState {
    $state = [pscustomobject]@{ KBs = @{}; RollupUbr = 0; PendingRollupUbr = 0; QfeOk = $false; CbsOk = $false }
    try {
        $names = @(Get-ChildItem -LiteralPath $Script:CbsPackages -Name -ErrorAction Stop)
        $i = 0
        foreach ($n in $names) {
            $i++
            $kbm = [regex]::Match($n, '_for_KB(\d{6,8})~')
            $rfm = [regex]::Match($n, '^Package_for_RollupFix~[^~]*~[^~]*~[^~]*~\d+\.(\d+)\.')
            if (-not $kbm.Success -and -not $rfm.Success) { continue }
            if ($kbm.Success -and $state.KBs[$kbm.Groups[1].Value] -eq 'Installed') { continue }   # already known - skip the registry read
            if ($i % 250 -eq 0) { Write-Progress -Id 1 -Activity 'Reading installed Windows updates' -Status "$i / $($names.Count)" -PercentComplete ([int](100 * $i / $names.Count)) }
            $st = Get-RegValue "$Script:CbsPackages\$n" 'CurrentState'
            if ($null -eq $st) { continue }
            $s = [int64]$st
            $isInstalled = ($s -eq 0x50 -or $s -eq 0x70 -or $s -eq 0x80)   # superseded / installed / permanent
            $isPending   = ($s -eq 0x60 -or $s -eq 0x65)                  # install pending (needs reboot)
            if (-not ($isInstalled -or $isPending)) { continue }
            if ($kbm.Success) {
                $kb = $kbm.Groups[1].Value
                if ($isInstalled) { $state.KBs[$kb] = 'Installed' }
                elseif (-not $state.KBs.ContainsKey($kb)) { $state.KBs[$kb] = 'PendingReboot' }
            }
            if ($rfm.Success) {
                $u = [int]$rfm.Groups[1].Value
                if ($isInstalled -and $u -gt $state.RollupUbr) { $state.RollupUbr = $u }
                if ($isPending -and $u -gt $state.PendingRollupUbr) { $state.PendingRollupUbr = $u }
            }
        }
        $state.CbsOk = $true
        Write-Progress -Id 1 -Activity 'Reading installed Windows updates' -Completed
    }
    catch { Write-Log "Component store package list not readable: $($_.Exception.Message)" WARN }
    try {
        foreach ($q in @(Get-CimInstance -ClassName Win32_QuickFixEngineering -ErrorAction Stop)) {
            $m = [regex]::Match([string]$q.HotFixID, 'KB(\d{6,8})')
            if ($m.Success -and -not $state.KBs.ContainsKey($m.Groups[1].Value)) { $state.KBs[$m.Groups[1].Value] = 'Installed' }
        }
        $state.QfeOk = $true
    }
    catch { Write-Log 'Installed Updates list (WMI) not readable - using the component store only.' WARN }
    return $state
}
#endregion

#region ------------------------------------------------------------------ Windows: patch set / plan
function Import-OsSet {
    param([string]$Root)
    $entries = @()
    $manifestPath = Join-Path $Root 'manifest.json'
    if (Test-Path -LiteralPath $manifestPath) {
        try {
            $m = Get-Manifest -Root $Root
            foreach ($e in @($m.Os)) {
                if (-not $e -or -not $e.RelativeDir) { continue }
                $ubr = 0
                if (([string]$e.TargetBuild) -match '^\d+\.(\d+)$') { $ubr = [int]$Matches[1] }
                $entries += [pscustomobject]@{
                    KB = [string]$e.KB; Title = [string]$e.Title; Family = [string]$e.Family; Arch = ([string]$e.Arch).ToLower()
                    Kind = [string]$e.Kind; DotNetTag = [string]$e.DotNetTag; Date = ConvertTo-Date $e.Date
                    TargetBuild = [string]$e.TargetBuild; TargetUbr = $ubr; RelativeDir = [string]$e.RelativeDir
                    FullDir = (Join-Path $Root ([string]$e.RelativeDir)); PrimaryFile = [string]$e.PrimaryFile
                    Files = @($e.Files); SizeBytes = [int64]$e.SizeBytes
                }
            }
            if ($entries.Count) { Write-Log ("Manifest lists {0} Windows update(s)." -f $entries.Count) OK; return $entries }
        }
        catch { Write-Log "manifest.json Windows section unreadable ($($_.Exception.Message)) - scanning folders." WARN; $entries = @() }
    }
    $osRoot = Join-Path $Root 'OS'
    if (-not (Test-Path -LiteralPath $osRoot)) { return $entries }
    foreach ($d in @(Get-ChildItem -LiteralPath $osRoot -Directory -Recurse -ErrorAction SilentlyContinue)) {
        $m = [regex]::Match($d.FullName, '\\OS\\([^\\]+)\\([^\\]+)\\(SSU|LCU|DotNet)(?:_([\d\.]+))?_KB(\d+)$', 'IgnoreCase')
        if (-not $m.Success) { continue }
        $msus = @(Get-ChildItem -LiteralPath $d.FullName -File -Filter '*.msu' -ErrorAction SilentlyContinue)
        if (-not $msus) { continue }
        $kb = $m.Groups[5].Value
        $primary = @($msus | Where-Object { $_.Name -match "kb$kb" })
        if (-not $primary) { $primary = @($msus | Sort-Object Length -Descending) }
        $files = @($msus | ForEach-Object { [pscustomobject]@{ FileName = $_.Name; RelativePath = $_.FullName.Substring($Root.Length).TrimStart('\'); Sha256 = '' } })
        $entries += [pscustomobject]@{
            KB = $kb; Title = $d.Name; Family = $m.Groups[1].Value; Arch = $m.Groups[2].Value.ToLower(); Kind = $m.Groups[3].Value
            DotNetTag = $m.Groups[4].Value; Date = $primary[0].LastWriteTime; TargetBuild = ''; TargetUbr = 0
            RelativeDir = $d.FullName.Substring($Root.Length).TrimStart('\'); FullDir = $d.FullName; PrimaryFile = $primary[0].Name
            Files = $files; SizeBytes = [int64](($msus | Measure-Object -Property Length -Sum).Sum)
        }
    }
    Write-Log ("Folder scan found {0} Windows update folder(s)." -f $entries.Count)
    return $entries
}

function Test-OlderOrSame {
    param($A, $B)
    if ($A.Date -lt $B.Date) { return $true }
    if ($A.Date -gt $B.Date) { return $false }
    return ([int64]('0' + $A.KB) -le [int64]('0' + $B.KB))
}

function New-OsPlan {
    param($Entries, $Os, $State, [string]$DotNet, $HasEsu)
    $plan = @()
    $mine = @($Entries | Where-Object { $_.Family -eq $Os.Family -and $_.Arch -eq $Os.Arch })
    # Build-number (UBR) comparison only exists on Windows 10/11-style builds. On Server 2012/R2 the
    # RollupFix package version means something else, so there only the KB list is trusted.
    $useUbr = ($Os.Build -ge 10240)
    $effectiveUbr = $Os.Ubr
    if ($useUbr -and $State.RollupUbr -gt $effectiveUbr)        { $effectiveUbr = $State.RollupUbr }
    if ($useUbr -and $State.PendingRollupUbr -gt $effectiveUbr) { $effectiveUbr = $State.PendingRollupUbr }
    $publicEnd = $Script:PublicEnd[$Os.Family]
    $esuKinds  = if ($Os.Family -like 'WS2012*') { @('LCU', 'DotNet') } else { @('LCU') }

    foreach ($kind in @('SSU', 'LCU', 'DotNet')) {
        if ($kind -eq 'DotNet' -and $SkipDotNet) { continue }
        $items = @()
        foreach ($e in @($mine | Where-Object { $_.Kind -eq $kind })) {
            $items += [pscustomobject]@{
                Type = 'OS'; Kind = $kind; KB = $e.KB; Title = $e.Title; Family = $e.Family; Arch = $e.Arch; Date = $e.Date
                DotNetTag = $e.DotNetTag; TargetBuild = $e.TargetBuild; TargetUbr = $e.TargetUbr; RelativeDir = $e.RelativeDir
                FullDir = $e.FullDir; PrimaryFile = $e.PrimaryFile; Files = $e.Files; SizeBytes = $e.SizeBytes
                Status = 'Needed'; Reason = ''; Fallback = $null
            }
        }
        if (-not $items) { continue }

        if ($kind -eq 'DotNet') {
            if (-not $DotNet -or $DotNet -eq 'older') {
                foreach ($p in $items) { $p.Status = 'NotApplicable'; $p.Reason = '.NET Framework 4.7.2 or later not detected' }
                $plan += $items; continue
            }
            $pool = @($items | Where-Object { $_.DotNetTag -eq $DotNet })
            if (-not $pool) { $pool = @($items | Where-Object { $_.Title -match ('\b' + [regex]::Escape($DotNet) + '\b') }) }
            foreach ($p in $items) {
                if ($pool -notcontains $p) { $p.Status = 'NotApplicable'; $p.Reason = "Package for .NET $($p.DotNetTag); this PC has .NET $DotNet" }
            }
        }

        # Installed already? (KB in component store / Installed Updates, or OS build already higher)
        $newestInstalled = $null
        foreach ($p in $items) {
            $isIn = $false
            if ($p.KB -and $State.KBs.ContainsKey($p.KB)) {
                $isIn = $true
                $p.Status = $(if ($State.KBs[$p.KB] -eq 'PendingReboot') { 'PendingReboot' } else { 'Installed' })
                $p.Reason = "KB$($p.KB) found in installed updates"
            }
            elseif ($useUbr -and $kind -eq 'LCU' -and $p.TargetUbr -gt 0 -and $effectiveUbr -ge $p.TargetUbr) {
                $isIn = $true
                $p.Status = $(if ($Os.Ubr -ge $p.TargetUbr) { 'Installed' } else { 'PendingReboot' })
                $p.Reason = "OS already at build $($Os.Build).$effectiveUbr (this update gives .$($p.TargetUbr))"
            }
            if ($isIn -and (-not $newestInstalled -or -not (Test-OlderOrSame $p $newestInstalled))) { $newestInstalled = $p }
        }

        if ($publicEnd -and $esuKinds -contains $kind -and $HasEsu -eq $false) {
            foreach ($p in $items) {
                if ($p.Status -eq 'Needed' -and $p.Date -gt $publicEnd) { $p.Status = 'NeedsESU'; $p.Reason = 'Extended Security Update - no active ESU licence on this machine' }
            }
        }

        foreach ($p in $items) {
            if ($p.Status -eq 'Needed' -and $newestInstalled -and (Test-OlderOrSame $p $newestInstalled)) {
                $p.Status = 'Superseded'; $p.Reason = "KB$($newestInstalled.KB) (same or newer) is already installed"
            }
        }

        # Cumulative: only the newest needed package is installed
        $needed = @($items | Where-Object { $_.Status -eq 'Needed' } | Sort-Object -Property Date, @{ Expression = { [int64]('0' + $_.KB) } })
        if ($needed.Count -gt 1) {
            $keep = $needed[$needed.Count - 1]
            for ($i = 0; $i -lt $needed.Count - 1; $i++) { $needed[$i].Status = 'Superseded'; $needed[$i].Reason = "Cumulative - KB$($keep.KB) contains it" }
            # ESU family with unknown ESU status: keep the last public update as a fallback
            if ($publicEnd -and $esuKinds -contains $kind -and $null -eq $HasEsu -and $keep.Date -gt $publicEnd) {
                $fb = @($needed | Where-Object { $_.Date -le $publicEnd } | Select-Object -Last 1)
                if ($fb) { $keep.Fallback = $fb[0]; $keep.Reason = "Falls back to KB$($fb[0].KB) if the ESU update is refused" }
            }
        }
        $plan += $items
    }

    foreach ($p in ($plan | Where-Object { $_.Status -eq 'Needed' })) {
        if (-not (Test-Path -LiteralPath (Join-Path $p.FullDir $p.PrimaryFile))) { $p.Status = 'MissingFile'; $p.Reason = "File not found: $($p.RelativeDir)\$($p.PrimaryFile)" }
    }
    return $plan
}
#endregion

#region ------------------------------------------------------------------ Windows: install
function Initialize-ServicingService {
    # Read the start type from the registry: Get-Service has no StartType before PowerShell 5.0
    $start = Get-RegValue 'HKLM:\SYSTEM\CurrentControlSet\Services\TrustedInstaller' 'Start'
    if ($null -eq $start) { Write-Log 'Windows Modules Installer (TrustedInstaller) service not found.' WARN; return $true }
    if ([int]$start -ne 4) { return $true }   # 4 = Disabled
    Write-Log 'The "Windows Modules Installer" (TrustedInstaller) service is DISABLED - Windows updates cannot install while it is disabled.' WARN
    if (Read-YesNo '  Set it to Manual for this run? (it must stay enabled until the reboot finishes the install)' $true) {
        Set-Service -Name 'TrustedInstaller' -StartupType Manual
        $Script:TiWasDisabled = $true
        Write-Log 'TrustedInstaller set to Manual.' OK
        return $true
    }
    return $false
}

function Get-DismResult {
    param([int]$Code)
    $hex = '0x{0:X8}' -f $Code
    $r = switch ($hex) {
        '0x00000000' { @('Installed', 'Success') }
        '0x00000BC2' { @('Installed', 'Success - reboot required') }
        '0x00000669' { @('Installed', 'Success - reboot initiated') }
        '0x800F081E' { @('NotApplicable', 'Not applicable (already installed, superseded, or wrong edition/licence)') }
        '0x80240017' { @('NotApplicable', 'Not applicable to this computer') }
        '0x800F0823' { @('Failed', 'A newer servicing stack (SSU) is required first') }
        '0x800F0922' { @('Failed', 'General failure - often a full System Reserved/EFI partition; see the DISM log') }
        '0x800F0831' { @('Failed', 'A prerequisite update is missing or the component store is damaged') }
        '0x80073712' { @('Failed', 'Component store is corrupt - run DISM /RestoreHealth with a source') }
        '0x800F0988' { @('Failed', 'Component store needs cleanup - run DISM /Online /Cleanup-Image /StartComponentCleanup') }
        '0x80070005' { @('Failed', 'Access denied') }
        '0x80070422' { @('Failed', 'A required service is disabled (Windows Modules Installer)') }
        '0x80070070' { @('Failed', 'Not enough disk space') }
        '0x8007000D' { @('Failed', 'Package data is invalid/corrupt - re-download') }
        '0x800F0920' { @('Failed', 'Servicing hang detected - reboot and retry') }
        default      { @('Failed', "DISM error $hex - see the DISM log") }
    }
    return [pscustomobject]@{ Status = $r[0]; Text = $r[1]; Hex = $hex }
}

# Server 2012 / 2012 R2: DISM there is safest with the .cab inside the MSU (wusa.exe would need the
# Windows Update service, which hardening often disables). Returns the cab paths in install order.
function Expand-MsuToCab {
    param([string]$Msu, [string]$Destination)
    $ErrorActionPreference = 'Continue'
    if (Test-Path -LiteralPath $Destination) { Remove-Item -LiteralPath $Destination -Recurse -Force -ErrorAction SilentlyContinue }
    New-Item -ItemType Directory -Path $Destination -Force | Out-Null
    $out = & "$env:SystemRoot\System32\expand.exe" "$Msu" '-F:*' "$Destination" 2>&1
    if ($LASTEXITCODE -ne 0) { throw "expand.exe could not unpack $(Split-Path $Msu -Leaf) ($LASTEXITCODE): $($out -join ' ')" }
    $cabs = @(Get-ChildItem -LiteralPath $Destination -Filter '*.cab' -File | Where-Object { $_.Name -notmatch '^WSUSSCAN\.cab$' } | Sort-Object Name)
    if (-not $cabs) { throw "No installable .cab inside $(Split-Path $Msu -Leaf)" }
    return @($cabs | ForEach-Object { $_.FullName })
}

function Invoke-DismAddPackage {
    param([string]$PackagePath, [string]$LogName, [string]$Activity)
    $dism = Join-Path $env:SystemRoot 'System32\Dism.exe'
    $log  = Join-Path $LogPath ('DISM_{0}_{1}.log' -f $LogName, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    $argList = '/Online /Add-Package /PackagePath:"{0}" /NoRestart /Quiet /LogPath:"{1}"' -f $PackagePath, $log
    Write-Log "  dism.exe $argList"
    $code = Invoke-ProcessWithProgress -FilePath $dism -Arguments $argList -Activity $Activity
    $r = Get-DismResult $code
    $r | Add-Member -NotePropertyName Log -NotePropertyValue $log -Force
    return $r
}

# Several results -> one: any failure = Failed, else any install = Installed, else NotApplicable
function Merge-DismResult {
    param($Results)
    $failed = @($Results | Where-Object { $_.Status -eq 'Failed' })
    if ($failed) { return $failed[0] }
    $inst = @($Results | Where-Object { $_.Status -eq 'Installed' })
    if ($inst) { return $inst[0] }
    return @($Results)[0]
}

function Install-OsUpdate {
    param($Item)
    $kbTag = if ($Item.KB) { "KB$($Item.KB)" } else { 'KB?' }
    $what  = switch ($Item.Kind) { 'DotNet' { ".NET $($Item.DotNetTag) update" } 'SSU' { 'Servicing stack update' } default { 'Windows cumulative update' } }
    $label = "$what $kbTag"
    $res = [pscustomobject]@{ Type = 'OS'; Item = $label; KB = $Item.KB; Status = 'Failed'; ExitCode = $null; Detail = ''; Log = '' }
    try {
        $stageDir = Join-Path $StagePath $Item.RelativeDir
        Write-Log ("Staging {0} ({1})" -f $label, (Format-Size $Item.SizeBytes)) STEP
        Copy-Folder -Source $Item.FullDir -Destination $stageDir -Activity "Copying $label"
        foreach ($f in @($Item.Files)) {
            $local = Join-Path $stageDir ([string]$f.FileName)
            if (-not (Test-Path -LiteralPath $local)) { throw "Staged file missing: $($f.FileName)" }
            Write-Log "  Verifying $($f.FileName)"
            Test-PatchSignature -Path $local -ExpectedSha256 ([string]$f.Sha256)
        }

        # files in KB order (checkpoint MSUs first)
        $ordered = @($Item.Files | Sort-Object -Property @{ Expression = { $km = [regex]::Match([string]$_.FileName, 'kb(\d+)', 'IgnoreCase'); if ($km.Success) { [int64]$km.Groups[1].Value } else { 0 } } })
        $useCab  = ($Item.Family -like 'WS2012*')
        $results = @()
        Write-Log '  Installing with DISM (a cumulative update can take 10-60 minutes)...'

        if ($useCab) {
            # Server 2012 / 2012 R2: unpack every MSU and add its .cab, in order
            $i = 0
            foreach ($f in $ordered) {
                $i++
                $cabDir = Join-Path $stageDir ('cab{0}' -f $i)
                $cabs = Expand-MsuToCab -Msu (Join-Path $stageDir ([string]$f.FileName)) -Destination $cabDir
                foreach ($cab in $cabs) {
                    $r = Invoke-DismAddPackage -PackagePath $cab -LogName ("{0}_{1}" -f $Item.Kind, ([IO.Path]::GetFileNameWithoutExtension($cab))) -Activity "Installing $(Split-Path $cab -Leaf)"
                    Write-Log "    $(Split-Path $cab -Leaf): $($r.Text)"
                    $results += $r
                    if ($r.Status -eq 'Failed') { break }
                }
                if (@($results | Where-Object { $_.Status -eq 'Failed' })) { break }
            }
        }
        elseif ($Item.Kind -eq 'DotNet' -and $ordered.Count -gt 1) {
            # .NET bundles (e.g. 3.5 + 4.8 packages): each package on its own; ones for a .NET
            # version that is not installed simply report "not applicable"
            foreach ($f in $ordered) {
                $r = Invoke-DismAddPackage -PackagePath (Join-Path $stageDir ([string]$f.FileName)) -LogName ("{0}_{1}" -f $Item.Kind, (([string]$f.FileName) -replace '\.msu$', '')) -Activity "Installing $($f.FileName)"
                Write-Log "    $($f.FileName): $($r.Text)"
                $results += $r
                if ($r.Status -eq 'Failed') { break }
            }
        }
        else {
            $r = Invoke-DismAddPackage -PackagePath (Join-Path $stageDir $Item.PrimaryFile) -LogName ("{0}_{1}" -f $Item.Kind, $kbTag) -Activity "Installing $label"
            $results += $r
            # Windows 11 24H2 checkpoint updates: if the one-shot install failed, apply each MSU in KB order
            if ($r.Status -eq 'Failed' -and $ordered.Count -gt 1) {
                Write-Log "  Combined install failed ($($r.Text)) - installing the $($ordered.Count) files one by one in order." WARN
                $results = @()
                foreach ($f in $ordered) {
                    $fr = Invoke-DismAddPackage -PackagePath (Join-Path $stageDir ([string]$f.FileName)) -LogName ("{0}_{1}" -f $Item.Kind, (([string]$f.FileName) -replace '\.msu$', '')) -Activity "Installing $($f.FileName)"
                    Write-Log "    $($f.FileName): $($fr.Text)"
                    $results += $fr
                    if ($fr.Status -eq 'Failed') { break }
                }
            }
        }

        $r = Merge-DismResult $results
        $res.ExitCode = $r.Hex
        $res.Status   = $r.Status
        $res.Detail   = $r.Text
        $res.Log      = $r.Log
        if ($r.Status -eq 'Installed') { $Script:RebootRequired = $true }
        $lvl = 'OK'; if ($r.Status -eq 'Failed') { $lvl = 'ERROR' } elseif ($r.Status -eq 'NotApplicable') { $lvl = 'WARN' }
        Write-Log "  Result: $($r.Status) - $($r.Text)" $lvl
        if ($r.Status -eq 'Failed') { Write-Log "  DISM log: $($res.Log)   (details also in C:\Windows\Logs\CBS\CBS.log)" ERROR }
    }
    catch {
        $res.Status = 'Failed'; $res.Detail = $_.Exception.Message
        Write-Log "  FAILED $label : $($_.Exception.Message)" ERROR
    }
    return $res
}
#endregion

#region ------------------------------------------------------------------ SQL Server: detection
# Instance id prefix -> version. MSSQL10_50 must be tested before MSSQL10.
$Script:SqlVersionMap = @(
    [pscustomobject]@{ Prefix = 'MSSQL10_50'; Version = '2008R2'; MajorMinor = '10.50'; LogFolder = '100' }
    [pscustomobject]@{ Prefix = 'MSSQL10';    Version = '2008';   MajorMinor = '10.0';  LogFolder = '100' }
    [pscustomobject]@{ Prefix = 'MSSQL11';    Version = '2012';   MajorMinor = '11.0';  LogFolder = '110' }
    [pscustomobject]@{ Prefix = 'MSSQL12';    Version = '2014';   MajorMinor = '12.0';  LogFolder = '120' }
)
$Script:SqlLcid = @{ 1033 = 'ENU'; 1031 = 'DEU'; 1036 = 'FRA'; 1041 = 'JPN'; 3082 = 'ESN'; 1034 = 'ESN'; 1040 = 'ITA'
    1042 = 'KOR'; 2052 = 'CHS'; 1028 = 'CHT'; 1046 = 'PTB'; 1049 = 'RUS' }
$Script:SqlNames = @{ '2008' = 'SQL Server 2008'; '2008R2' = 'SQL Server 2008 R2'; '2012' = 'SQL Server 2012'; '2014' = 'SQL Server 2014' }

function ConvertTo-SqlVersion {
    param([string]$Text)
    $m = [regex]::Match([string]$Text, '^\s*(\d+)\.(\d+)\.(\d+)(?:\.(\d+))?')
    if (-not $m.Success) { return $null }
    $rev = if ($m.Groups[4].Success) { $m.Groups[4].Value } else { '0' }
    return [version]('{0}.{1}.{2}.{3}' -f $m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value, $rev)
}

# Every SQL Server database-engine instance on this machine (64-bit and 32-bit registry views).
function Get-InstalledSql {
    param([string]$OsArch)
    $list  = @()
    $roots = @([pscustomobject]@{ Base = 'HKLM:\SOFTWARE\Microsoft\Microsoft SQL Server'; Arch = $OsArch })
    if ($OsArch -eq 'x64') { $roots += [pscustomobject]@{ Base = 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\Microsoft SQL Server'; Arch = 'x86' } }
    foreach ($root in $roots) {
        $namesKey = "$($root.Base)\Instance Names\SQL"
        if (-not (Test-Path -LiteralPath $namesKey)) { continue }
        $props = Get-ItemProperty -LiteralPath $namesKey -ErrorAction SilentlyContinue
        if (-not $props) { continue }
        $psProps = @('PSPath', 'PSParentPath', 'PSChildName', 'PSDrive', 'PSProvider')
        foreach ($pr in @($props.PSObject.Properties | Where-Object { $psProps -notcontains $_.Name })) {
            $instName = [string]$pr.Name
            $instId   = [string]$pr.Value
            $map = $null
            foreach ($vm in $Script:SqlVersionMap) { if ($instId -like "$($vm.Prefix).*") { $map = $vm; break } }
            $idKey = "$($root.Base)\$instId"
            $setup = "$idKey\Setup"
            $patchLevel = [string](Get-RegValue $setup 'PatchLevel')
            $curVer     = [string](Get-RegValue "$idKey\MSSQLServer\CurrentVersion" 'CurrentVersion')
            if (-not $map) {
                $list += [pscustomobject]@{ Name = $instName; Id = $instId; Version = 'other'; Arch = $root.Arch; Build = $null
                    BuildText = $(if ($patchLevel) { $patchLevel } else { $curVer }); Sp = 0; Edition = [string](Get-RegValue $setup 'Edition')
                    Lang = 'ENU'; Clustered = $false; LogFolder = $null; MajorMinor = $null }
                continue
            }
            # The registry PatchLevel holds "major.SP.build.rev" (e.g. 12.3.6449.1); the real build is
            # major.minor.build.rev (12.0.6449.1). Take build.rev from whichever value is higher.
            $best = $null
            foreach ($t in @($patchLevel, $curVer)) {
                $mm = [regex]::Match([string]$t, '^\d+\.\d+\.(\d+)\.(\d+)')
                if ($mm.Success) {
                    $v = [version]('{0}.{1}.{2}' -f $map.MajorMinor, $mm.Groups[1].Value, $mm.Groups[2].Value)
                    if (-not $best -or $v -gt $best) { $best = $v }
                }
            }
            $sp = 0
            $spReg = Get-RegValue $setup 'SP'
            if ($null -ne $spReg) { $sp = [int]$spReg }
            elseif ($patchLevel -match '^\d+\.(\d+)\.') {
                $minor = [int]$Matches[1]
                if ($map.Version -eq '2008R2') { $minor = $minor - 50 }
                if ($minor -gt 0) { $sp = $minor }
            }
            $lcid = Get-RegValue $setup 'Language'
            $lang = 'ENU'
            if ($null -ne $lcid -and $Script:SqlLcid.ContainsKey([int]$lcid)) { $lang = $Script:SqlLcid[[int]$lcid] }
            $list += [pscustomobject]@{
                Name      = $instName
                Id        = $instId
                Version   = $map.Version
                Arch      = $root.Arch
                Build     = $best
                BuildText = $(if ($best) { $best.ToString() } else { 'unknown' })
                Sp        = $sp
                Edition   = [string](Get-RegValue $setup 'Edition')
                Lang      = $lang
                Clustered = (Test-Path -LiteralPath "$idKey\Cluster")
                LogFolder = $map.LogFolder
                MajorMinor = $map.MajorMinor
            }
        }
    }
    return $list
}

# KB numbers of SQL Server service packs / hotfixes listed in Programs and Features
function Get-InstalledSqlKbs {
    $kbs = @{}
    foreach ($root in $Script:UninstallRoots) {
        foreach ($k in @(Get-ChildItem -LiteralPath $root -ErrorAction SilentlyContinue)) {
            $dn = [string](Get-RegValue $k.PSPath 'DisplayName')
            if ($dn -notmatch 'SQL Server') { continue }
            foreach ($mm in [regex]::Matches($dn, 'KB(\d{6,8})')) { $kbs[$mm.Groups[1].Value] = $true }
        }
    }
    return $kbs
}
#endregion

#region ------------------------------------------------------------------ SQL Server: patch set / plan
function Import-SqlSet {
    param([string]$Root)
    $entries = @()
    try {
        $m = Get-Manifest -Root $Root
        foreach ($e in @($m.Sql)) {
            if (-not $e -or -not $e.RelativeDir) { continue }
            $entries += [pscustomobject]@{
                KB = [string]$e.KB; Title = [string]$e.Title; Version = [string]$e.Version; Arch = ([string]$e.Arch).ToLower()
                Kind = [string]$e.Kind; SpLevel = [int]$e.SpLevel; Branch = [string]$e.Branch; Date = ConvertTo-Date $e.Date
                TargetVersion = ConvertTo-SqlVersion ([string]$e.TargetVersion); RelativeDir = [string]$e.RelativeDir
                FullDir = (Join-Path $Root ([string]$e.RelativeDir)); PrimaryFile = [string]$e.PrimaryFile
                Files = @($e.Files); SizeBytes = [int64]$e.SizeBytes
            }
        }
        if ($entries.Count) { Write-Log ("Manifest lists {0} SQL Server package(s)." -f $entries.Count) OK; return $entries }
    }
    catch { Write-Log "manifest.json SQL section unreadable ($($_.Exception.Message)) - scanning folders." WARN; $entries = @() }

    $sqlRoot = Join-Path $Root 'SQL'
    if (-not (Test-Path -LiteralPath $sqlRoot)) { return $entries }
    foreach ($d in @(Get-ChildItem -LiteralPath $sqlRoot -Directory -Recurse -ErrorAction SilentlyContinue)) {
        $m = [regex]::Match($d.FullName, '\\SQL\\SQL(2008R2|2008|2012|2014)\\(x64|x86)\\SP(\d)_(SP|SEC|CU)(?:_(GDR|CU|Any))?_KB(\d+)$', 'IgnoreCase')
        if (-not $m.Success) { continue }
        $exes = @(Get-ChildItem -LiteralPath $d.FullName -File -Filter '*.exe' -ErrorAction SilentlyContinue)
        if (-not $exes) { continue }
        $vm = @($Script:SqlVersionMap | Where-Object { $_.Version -eq $m.Groups[1].Value })[0]
        $files = @(); $tv = $null
        foreach ($x in $exes) {
            $lm = [regex]::Match($x.Name, '-(ENU|DEU|FRA|JPN|ESN|ITA|KOR|CHS|CHT|PTB|RUS)(?=[-_.])', 'IgnoreCase')
            $files += [pscustomobject]@{ FileName = $x.Name; Lang = $(if ($lm.Success) { $lm.Groups[1].Value.ToUpper() } else { $null }); Sha256 = '' }
            if (-not $tv) {
                $v = ConvertTo-SqlVersion ([string]$x.VersionInfo.ProductVersion)
                if ($v -and ('{0}.{1}' -f $v.Major, $v.Minor) -eq $vm.MajorMinor -and $v.Build -ge 1000) { $tv = $v }
            }
        }
        $entries += [pscustomobject]@{
            KB = $m.Groups[6].Value; Title = $d.Name; Version = $m.Groups[1].Value; Arch = $m.Groups[2].Value.ToLower()
            Kind = $m.Groups[4].Value.ToUpper(); SpLevel = [int]$m.Groups[3].Value; Branch = $m.Groups[5].Value; Date = $exes[0].LastWriteTime
            TargetVersion = $tv; RelativeDir = $d.FullName.Substring($Root.Length).TrimStart('\'); FullDir = $d.FullName
            PrimaryFile = $exes[0].Name; Files = $files; SizeBytes = [int64](($exes | Measure-Object -Property Length -Sum).Sum)
        }
    }
    Write-Log ("Folder scan found {0} SQL Server package folder(s)." -f $entries.Count)
    return $entries
}

function New-SqlPlanItem {
    param($Entry, [string]$Status, [string]$Reason, $Instances)
    return [pscustomobject]@{
        Type = 'SQL'; Kind = $Entry.Kind; KB = $Entry.KB; Title = $Entry.Title; Version = $Entry.Version; Arch = $Entry.Arch
        SpLevel = $Entry.SpLevel; Branch = $Entry.Branch; Date = $Entry.Date; TargetVersion = $Entry.TargetVersion
        RelativeDir = $Entry.RelativeDir; FullDir = $Entry.FullDir; PrimaryFile = $Entry.PrimaryFile; Files = $Entry.Files
        SizeBytes = $Entry.SizeBytes; Status = $Status; Reason = $Reason
        Instances = (@($Instances | ForEach-Object { $_.Name }) -join ', '); Group = "$($Entry.Version)|$($Entry.Arch)"
        LogFolder = @($Instances)[0].LogFolder; Lang = @($Instances)[0].Lang; Fallback = $null
    }
}

# Newest of a list (by date, then KB number)
function Select-Newest {
    param($Items)
    $s = @($Items | Sort-Object -Property Date, @{ Expression = { [int64]('0' + $_.KB) } })
    if ($s.Count) { return $s[$s.Count - 1] }
    return $null
}

function New-SqlPlan {
    param($Entries, $Instances, [hashtable]$InstalledKbs)
    $plan = @()
    foreach ($g in @($Instances | Where-Object { $_.Version -ne 'other' } | Group-Object { "$($_.Version)|$($_.Arch)" })) {
        $inst = @($g.Group)
        $ver  = $inst[0].Version; $arch = $inst[0].Arch
        $vName = "$($Script:SqlNames[$ver]) $arch"
        $mine = @($Entries | Where-Object { $_.Version -eq $ver -and $_.Arch -eq $arch })
        if (-not $mine) {
            Write-Log "The patch source has no packages for $vName - download it with Script 1." WARN
            continue
        }
        if (@($inst | Where-Object { $_.Clustered })) {
            foreach ($e in $mine) { $plan += New-SqlPlanItem $e 'Manual' 'Failover cluster instance - patch each node by hand (rolling update)' $inst }
            Write-Log "$vName has a failover cluster instance - it is not patched automatically." WARN
            continue
        }
        $minSp    = [int](($inst | Measure-Object -Property Sp -Minimum).Minimum)
        $builds   = @($inst | Where-Object { $_.Build } | ForEach-Object { $_.Build } | Sort-Object)
        $minBuild = if ($builds) { $builds[0] } else { $null }
        $maxBuild = if ($builds) { $builds[$builds.Count - 1] } else { $null }

        # 1) Service pack
        $targetSp = $minSp; $spNeeded = $false
        $sps = @($mine | Where-Object { $_.Kind -eq 'SP' } | Sort-Object -Property SpLevel, Date)
        if ($sps) {
            $newestSp = $sps[$sps.Count - 1]
            foreach ($e in $sps) {
                if ($e -ne $newestSp) { $plan += New-SqlPlanItem $e 'Superseded' "Older service pack (SP$($newestSp.SpLevel) is available)" $inst; continue }
                if ($e.SpLevel -gt $minSp) {
                    $plan += New-SqlPlanItem $e 'Needed' "Instance(s) at SP$minSp - Service Pack $($e.SpLevel) is the baseline for the security updates" $inst
                    $spNeeded = $true; $targetSp = $e.SpLevel
                }
                else { $plan += New-SqlPlanItem $e 'Installed' "All instances already at SP$minSp or later" $inst }
            }
        }

        # 2) Non-security cumulative updates (only present if they were downloaded)
        $cuItems = @()
        foreach ($e in @($mine | Where-Object { $_.Kind -eq 'CU' })) {
            if ($e.SpLevel -ne $targetSp)                                         { $plan += New-SqlPlanItem $e 'NotApplicable' "For SP$($e.SpLevel); instances will be at SP$targetSp" $inst; continue }
            if ($e.KB -and $InstalledKbs.ContainsKey($e.KB))                      { $plan += New-SqlPlanItem $e 'Installed' "KB$($e.KB) is in Installed Programs" $inst; continue }
            if (-not $spNeeded -and $e.TargetVersion -and $minBuild -and $minBuild -ge $e.TargetVersion) { $plan += New-SqlPlanItem $e 'Installed' "Instances already at build $minBuild" $inst; continue }
            $cuItems += New-SqlPlanItem $e 'Needed' '' $inst
        }
        $cuNeeded = Select-Newest $cuItems
        foreach ($c in $cuItems) { if ($c -ne $cuNeeded) { $c.Status = 'Superseded'; $c.Reason = "Cumulative - KB$($cuNeeded.KB) contains it" } }
        $plan += $cuItems

        # 3) Security updates (GDR / CU branch)
        $secItems = @()
        foreach ($e in @($mine | Where-Object { $_.Kind -eq 'SEC' })) {
            if ($e.SpLevel -ne $targetSp) {
                $why = if ($e.SpLevel -gt $targetSp) { "Needs SP$($e.SpLevel) first - download that service pack with Script 1" } else { "For SP$($e.SpLevel); instances are at SP$targetSp" }
                $plan += New-SqlPlanItem $e 'NotApplicable' $why $inst; continue
            }
            if ($e.KB -and $InstalledKbs.ContainsKey($e.KB)) { $plan += New-SqlPlanItem $e 'Installed' "KB$($e.KB) is in Installed Programs" $inst; continue }
            if (-not $spNeeded -and -not $cuNeeded -and $e.TargetVersion -and $minBuild -and $minBuild -ge $e.TargetVersion) {
                $plan += New-SqlPlanItem $e 'Installed' "All instances already at build $minBuild (this update gives $($e.TargetVersion))" $inst; continue
            }
            $secItems += New-SqlPlanItem $e 'Needed' '' $inst
        }
        if ($secItems) {
            $gdr = Select-Newest @($secItems | Where-Object { $_.Branch -eq 'GDR' })
            $cu  = Select-Newest @($secItems | Where-Object { $_.Branch -eq 'CU' })
            $any = Select-Newest @($secItems | Where-Object { $_.Branch -ne 'GDR' -and $_.Branch -ne 'CU' })
            # Which branch are the instances on? GDR builds always stay below the first CU build of
            # a service pack, so an instance newer than the GDR package is on the CU branch.
            $chosen = $null; $why = ''
            if ($cuNeeded)                     { $chosen = $cu;  $why = 'CU branch (a cumulative update is installed in this run)' }
            elseif ($spNeeded)                 { $chosen = $gdr; $why = 'GDR branch (fresh service pack)' }
            elseif ($gdr -and $gdr.TargetVersion -and $maxBuild) {
                if ($maxBuild -lt $gdr.TargetVersion) { $chosen = $gdr; $why = "GDR branch (instances at $maxBuild, below GDR build $($gdr.TargetVersion))" }
                else                                  { $chosen = $cu;  $why = "CU branch (instances at $maxBuild, above the GDR line)" }
            }
            elseif ($gdr -and $cu)             { $chosen = $gdr; $why = 'GDR branch first; the CU-branch update is tried if setup refuses it'; $gdr.Fallback = $cu }
            if (-not $chosen) { if ($gdr) { $chosen = $gdr; $why = 'GDR branch' } elseif ($cu) { $chosen = $cu; $why = 'CU branch' } }
            if ($any -and (-not $chosen -or $any.Date -gt $chosen.Date)) { $chosen = $any; $why = 'Security update' }
            foreach ($s in $secItems) {
                if ($s -eq $chosen) { $s.Reason = $why; continue }
                if ($chosen.Fallback -and $s -eq $chosen.Fallback) { $s.Status = 'Fallback'; $s.Reason = "Used only if KB$($chosen.KB) is refused"; continue }
                if ($s.Branch -eq $chosen.Branch) { $s.Status = 'Superseded'; $s.Reason = "Cumulative - KB$($chosen.KB) contains it" }
                else { $s.Status = 'NotApplicable'; $s.Reason = "Other servicing branch ($($s.Branch)); instances use $($chosen.Branch)" }
            }
            $plan += $secItems
        }
    }
    foreach ($p in ($plan | Where-Object { $_.Status -eq 'Needed' })) {
        if (-not (Test-Path -LiteralPath (Join-Path $p.FullDir $p.PrimaryFile))) { $p.Status = 'MissingFile'; $p.Reason = "File not found: $($p.RelativeDir)\$($p.PrimaryFile)" }
    }
    return $plan
}
#endregion

#region ------------------------------------------------------------------ SQL Server: install
# Package file matching the instances' language (language-neutral or English as fallback)
function Select-SqlFile {
    param($Item)
    $files = @($Item.Files)
    $hit = @($files | Where-Object { $_.Lang -and $_.Lang -eq $Item.Lang })
    if (-not $hit) { $hit = @($files | Where-Object { -not $_.Lang }) }
    if (-not $hit) { $hit = @($files | Where-Object { $_.Lang -eq 'ENU' }) }
    if (-not $hit) { $hit = $files }
    if ($hit.Count -gt 0 -and $hit[0].Lang -and $hit[0].Lang -ne $Item.Lang) {
        Write-Log "  No $($Item.Lang) package downloaded for KB$($Item.KB) - using $($hit[0].Lang). Download the instance language with Script 1 (-Languages) if setup refuses it." WARN
    }
    return $hit[0]
}

# Key lines of SQL setup's Summary.txt written by this run (or $null)
function Get-SqlSetupSummary {
    param($Item, [datetime]$Since)
    $pf = if ($Item.Arch -eq 'x86' -and ${env:ProgramFiles(x86)}) { ${env:ProgramFiles(x86)} } else { $env:ProgramFiles }
    $path = "$pf\Microsoft SQL Server\$($Item.LogFolder)\Setup Bootstrap\Log\Summary.txt"
    if (-not (Test-Path -LiteralPath $path)) { return $null }
    $fi = Get-Item -LiteralPath $path
    if ($fi.LastWriteTime -lt $Since.AddMinutes(-1)) { return $null }
    $copy = Join-Path $LogPath ('SQL_Summary_{0}_KB{1}_{2}.txt' -f $Item.Version, $Item.KB, (Get-Date -Format 'yyyyMMdd_HHmmss'))
    Copy-Item -LiteralPath $path -Destination $copy -Force -ErrorAction SilentlyContinue
    $text  = Get-Content -LiteralPath $path -Raw
    $lines = @(Get-Content -LiteralPath $path | Where-Object { $_ -match 'Exit code \(Decimal\)|Exit message|Final result|Exit facility code|Requested action' } | ForEach-Object { $_.Trim() })
    return [pscustomobject]@{ Text = [string]$text; Lines = $lines; Copy = $copy }
}

function Install-SqlUpdate {
    param($Item)
    $kindText = switch ($Item.Kind) { 'SP' { "Service Pack $($Item.SpLevel)" } 'CU' { 'Cumulative update' } default { "Security update ($($Item.Branch))" } }
    $label = "$($Script:SqlNames[$Item.Version]) $($Item.Arch) $kindText KB$($Item.KB)"
    $res = [pscustomobject]@{ Type = 'SQL'; Item = $label; KB = $Item.KB; Status = 'Failed'; ExitCode = $null; Detail = ''; Log = '' }
    try {
        $file = Select-SqlFile $Item
        $stageDir = Join-Path $StagePath $Item.RelativeDir
        Write-Log ("Staging {0} ({1})" -f $label, [string]$file.FileName) STEP
        Copy-Folder -Source $Item.FullDir -Destination $stageDir -Filter ([string]$file.FileName) -Activity "Copying $label"
        $local = Join-Path $stageDir ([string]$file.FileName)
        if (-not (Test-Path -LiteralPath $local)) { throw "Staged file missing: $($file.FileName)" }
        Test-PatchSignature -Path $local -ExpectedSha256 ([string]$file.Sha256)

        # SQL Server 2008 setup does not know /IAcceptSQLServerLicenseTerms (added in 2008 R2)
        $argList = if ($Item.Version -eq '2008') { '/quiet /Action=Patch /AllInstances' } else { '/quiet /IAcceptSQLServerLicenseTerms /Action=Patch /AllInstances' }
        Write-Log "  Installing on instance(s) $($Item.Instances): $($file.FileName) $argList"
        Write-Log '  SQL Server services are stopped and restarted during the update (typically 10-40 minutes).' WARN
        $start = Get-Date
        $code  = Invoke-ProcessWithProgress -FilePath $local -Arguments $argList -Activity "Installing $label"
        $sum   = Get-SqlSetupSummary -Item $Item -Since $start
        $res.ExitCode = $code
        if ($sum) {
            $res.Log = $sum.Copy
            foreach ($l in $sum.Lines) { Write-Log "    $l" }
        }
        $text = if ($sum) { $sum.Text } else { '' }
        if ($code -eq 0) { $res.Status = 'Installed'; $res.Detail = 'Success' }
        elseif ($code -eq 3010) { $res.Status = 'Installed'; $res.Detail = 'Success - reboot required'; $Script:RebootRequired = $true }
        elseif ($text -match 'no SQL Server instances or shared features that can be updated|not applicable|is not supported on this|higher version|already been applied|already installed') {
            $res.Status = 'NotApplicable'; $res.Detail = 'Setup found nothing this package can update (other branch or already newer)'
        }
        elseif ($text -match 'RebootRequiredCheck|restart the computer|computer restart is required|pending restart') {
            $res.Status = 'Deferred'; $res.Detail = 'A reboot is pending - reboot, then run this script again'; $Script:RebootRequired = $true
        }
        else {
            $msg = @($sum.Lines | Where-Object { $_ -match 'Exit message' } | Select-Object -First 1)
            $res.Detail = $(if ($msg) { [string]$msg[0] } else { ('SQL setup exit code {0} (0x{0:X8})' -f $code) })
        }
        $lvl = 'OK'; if ($res.Status -eq 'Failed') { $lvl = 'ERROR' } elseif ($res.Status -ne 'Installed') { $lvl = 'WARN' }
        Write-Log "  Result: $($res.Status) - $($res.Detail)" $lvl
        if ($res.Status -eq 'Failed') {
            Write-Log "  SQL setup logs: $(if ($res.Log) { $res.Log } else { 'C:\Program Files\Microsoft SQL Server\<NNN>\Setup Bootstrap\Log' })" ERROR
        }
    }
    catch {
        $res.Status = 'Failed'; $res.Detail = $_.Exception.Message
        Write-Log "  FAILED $label : $($_.Exception.Message)" ERROR
    }
    return $res
}
#endregion

#region ------------------------------------------------------------------ PostgreSQL (EDB installer)
# Version reported by the server binary itself ("postgres (PostgreSQL) 16.4"). postgres -V is
# answered before the "do not run as administrator" check, so it is safe from an elevated prompt.
function Get-PgBinaryVersion {
    param([string]$BaseDir)
    if (-not $BaseDir) { return $null }
    $exe = Join-Path $BaseDir 'bin\postgres.exe'
    if (-not (Test-Path -LiteralPath $exe)) { return $null }
    $ErrorActionPreference = 'Continue'
    try {
        $out = (& $exe -V 2>&1 | Out-String)
        $m = [regex]::Match($out, 'PostgreSQL\)\s+(\d+\.\d+(?:\.\d+)?)')
        if ($m.Success) { return $m.Groups[1].Value }
    }
    catch { }
    try {
        $pv = [string](Get-Item -LiteralPath $exe).VersionInfo.ProductVersion
        $m = [regex]::Match($pv, '^(\d+\.\d+(?:\.\d+)?)')
        if ($m.Success) { return $m.Groups[1].Value }
    }
    catch { }
    return $null
}

function Get-PgMajor {
    param([string]$Version)
    if ($Version -match '^(9\.\d+)') { return $Matches[1] }   # 9.6.24 -> 9.6
    return ([string]$Version).Split('.')[0]                    # 16.4   -> 16
}

# EDB installations: HKLM\SOFTWARE\PostgreSQL\Installations\<id> (+ WOW6432Node for 32-bit)
function Get-InstalledPostgres {
    $list = @()
    $roots = @(
        [pscustomobject]@{ Key = 'HKLM:\SOFTWARE\PostgreSQL'; Arch = 'x64' },
        [pscustomobject]@{ Key = 'HKLM:\SOFTWARE\WOW6432Node\PostgreSQL'; Arch = 'x86' }
    )
    foreach ($r in $roots) {
        $instKey = "$($r.Key)\Installations"
        if (-not (Test-Path -LiteralPath $instKey)) { continue }
        foreach ($k in @(Get-ChildItem -LiteralPath $instKey -ErrorAction SilentlyContinue)) {
            $p = Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue
            if (-not $p) { continue }
            $base   = [string]$p.'Base Directory'
            $data   = [string]$p.'Data Directory'
            $svc    = [string]$p.'Service ID'
            $ver    = Get-PgBinaryVersion $base
            if (-not $ver -and ([string]$p.Version) -match '^(\d+\.\d+(?:\.\d+)?)') { $ver = $Matches[1] }
            $port = $null
            if ($svc) { $port = Get-RegValue "$($r.Key)\Services\$svc" 'Port' }
            $svcObj = $null
            if ($svc) { $svcObj = Get-Service -Name $svc -ErrorAction SilentlyContinue }
            $list += [pscustomobject]@{
                Id            = $k.PSChildName
                Version       = $ver
                Major         = $(if ($ver) { Get-PgMajor $ver } else { $null })
                Arch          = $r.Arch
                BaseDir       = $base
                DataDir       = $data
                Service       = $svc
                ServiceStatus = $(if ($svcObj) { [string]$svcObj.Status } else { 'not found' })
                Port          = $port
                Branding      = [string]$p.Branding
                # "Command line tools only" installs leave Base Directory empty and have no server binary
                HasServer     = [bool]($base -and (Test-Path -LiteralPath (Join-Path $base 'bin\postgres.exe')))
            }
        }
    }
    return $list
}

function Import-PgSet {
    param([string]$Root)
    $entries = @()
    try {
        $m = Get-Manifest -Root $Root
        foreach ($e in @($m.Pg)) {
            if (-not $e -or -not $e.Version -or -not $e.RelativePath) { continue }
            $entries += [pscustomobject]@{
                Major = [string]$e.Major; Version = [string]$e.Version; FileName = [string]$e.FileName
                RelativePath = [string]$e.RelativePath; FullPath = (Join-Path $Root ([string]$e.RelativePath))
                Sha256 = [string]$e.Sha256; SizeBytes = [int64]$e.SizeBytes; EolDate = [string]$e.EolDate
                Supported = [bool]$e.Supported; ReleaseNotes = [string]$e.ReleaseNotes; Date = ConvertTo-Date $e.Downloaded
            }
        }
        if ($entries.Count) { Write-Log ("Manifest lists {0} PostgreSQL installer(s)." -f $entries.Count) OK; return $entries }
    }
    catch { Write-Log "manifest.json PostgreSQL section unreadable ($($_.Exception.Message)) - scanning folders." WARN; $entries = @() }

    $pgRoot = Join-Path $Root 'PG'
    if (-not (Test-Path -LiteralPath $pgRoot)) { return $entries }
    foreach ($f in @(Get-ChildItem -LiteralPath $pgRoot -Filter 'postgresql-*-windows-x64.exe' -File -Recurse -ErrorAction SilentlyContinue)) {
        $m = [regex]::Match($f.Name, '^postgresql-(\d+\.\d+(?:\.\d+)?)-\d+-windows-x64\.exe$', 'IgnoreCase')
        if (-not $m.Success) { continue }
        $v = $m.Groups[1].Value
        $entries += [pscustomobject]@{
            Major = (Get-PgMajor $v); Version = $v; FileName = $f.Name; RelativePath = $f.FullName.Substring($Root.Length).TrimStart('\')
            FullPath = $f.FullName; Sha256 = ''; SizeBytes = $f.Length; EolDate = ''; Supported = $true
            ReleaseNotes = "https://www.postgresql.org/docs/release/$v/"; Date = $f.LastWriteTime
        }
    }
    Write-Log ("Folder scan found {0} PostgreSQL installer(s)." -f $entries.Count)
    return $entries
}

function New-PgPlan {
    param($Entries, $Installs)
    $plan = @()
    foreach ($i in $Installs) {
        $item = [pscustomobject]@{
            Type = 'PG'; Major = $i.Major; InstalledVersion = $i.Version; Version = ''; Id = $i.Id; Service = $i.Service
            BaseDir = $i.BaseDir; DataDir = $i.DataDir; Port = $i.Port; FileName = ''; RelativePath = ''; FullPath = ''
            Sha256 = ''; SizeBytes = 0; ReleaseNotes = ''; Date = (Get-Date); Status = 'Needed'; Reason = ''
        }
        if ($i.Arch -ne 'x64') { $item.Status = 'NotApplicable'; $item.Reason = '32-bit PostgreSQL - EDB publishes 64-bit installers only'; $plan += $item; continue }
        if (-not $i.HasServer) { $item.Status = 'NotApplicable'; $item.Reason = 'No PostgreSQL server here (command-line tools only) - running the server installer would ADD a server, so it is skipped'; $plan += $item; continue }
        if (-not $i.Version) { $item.Status = 'Manual'; $item.Reason = "Version unreadable from $($i.BaseDir)\bin\postgres.exe"; $plan += $item; continue }
        $cands = @($Entries | Where-Object { $_.Major -eq $i.Major } | Sort-Object -Property @{ Expression = { [version]$_.Version } })
        if (-not $cands) {
            $item.Status = 'NoSource'; $item.Reason = "No PostgreSQL $($i.Major) installer in the patch source - pick row 'PostgreSQL $($i.Major)' in Script 1"
            $plan += $item; continue
        }
        $new = $cands[$cands.Count - 1]
        $item.Version = $new.Version; $item.FileName = $new.FileName; $item.RelativePath = $new.RelativePath; $item.FullPath = $new.FullPath
        $item.Sha256 = $new.Sha256; $item.SizeBytes = $new.SizeBytes; $item.ReleaseNotes = $new.ReleaseNotes; $item.Date = $new.Date
        if ([version]$i.Version -ge [version]$new.Version) {
            $item.Status = 'Installed'; $item.Reason = "Already at $($i.Version) (newest in source: $($new.Version))"
        }
        else {
            $item.Reason = "$($i.Version) -> $($new.Version)"
            if ($new.EolDate -and -not $new.Supported) { $item.Reason += " (final release - PostgreSQL $($i.Major) is end of life)" }
            if (-not (Test-Path -LiteralPath $new.FullPath)) { $item.Status = 'MissingFile'; $item.Reason = "File not found: $($new.RelativePath)" }
        }
        $plan += $item
    }
    return $plan
}

function Install-PgUpdate {
    param($Item)
    $label = "PostgreSQL $($Item.InstalledVersion) -> $($Item.Version) [$($Item.Service)]"
    $res = [pscustomobject]@{ Type = 'PostgreSQL'; Item = $label; KB = ''; Status = 'Failed'; ExitCode = $null; Detail = ''; Log = '' }
    try {
        $srcDir   = Split-Path -Path $Item.FullPath -Parent
        $stageDir = Join-Path $StagePath (Split-Path -Path $Item.RelativePath -Parent)
        Write-Log ("Staging {0} ({1})" -f $Item.FileName, (Format-Size $Item.SizeBytes)) STEP
        Copy-Folder -Source $srcDir -Destination $stageDir -Filter $Item.FileName -Activity "Copying $($Item.FileName)"
        $local = Join-Path $stageDir $Item.FileName
        Test-PatchSignature -Path $local -ExpectedSha256 $Item.Sha256 -Signer 'EnterpriseDB'

        # On an existing installation of the same major version the EDB installer runs as an upgrade:
        # it keeps the data directory, port, service and accounts, and ignores install options.
        $argList = '--mode unattended --unattendedmodeui none'
        if ($PgInstallerOptions) { $argList = "$argList $PgInstallerOptions" }
        Write-Log "  Running: $($Item.FileName) $argList"
        Write-Log "  The PostgreSQL service '$($Item.Service)' is stopped and restarted - client connections are dropped." WARN
        $start = Get-Date
        $code  = Invoke-ProcessWithProgress -FilePath $local -Arguments $argList -Activity "Installing PostgreSQL $($Item.Version)" -TimeoutMinutes $PgTimeoutMinutes
        $res.ExitCode = $code

        # keep the installer's own log (written to %TEMP%)
        $logs = @(Get-ChildItem -LiteralPath $env:TEMP -Filter '*.log' -File -ErrorAction SilentlyContinue |
            Where-Object { $_.Name -match 'install-postgresql|bitrock|postgresql' -and $_.LastWriteTime -ge $start.AddMinutes(-1) })
        foreach ($l in $logs) {
            $dst = Join-Path $LogPath ('PG_{0}_{1}_{2}' -f $Item.Version, (Get-Date -Format 'yyyyMMdd_HHmmss'), $l.Name)
            Copy-Item -LiteralPath $l.FullName -Destination $dst -Force -ErrorAction SilentlyContinue
            $res.Log = $dst
        }

        $after = Get-PgBinaryVersion $Item.BaseDir
        if ($after -and ([version]$after -ge [version]$Item.Version)) {
            $res.Status = 'Installed'; $res.Detail = "Now at $after"
            if ($Item.Service) {
                $svc = Get-Service -Name $Item.Service -ErrorAction SilentlyContinue
                if ($svc -and [string]$svc.Status -ne 'Running') {
                    Write-Log "  Service $($Item.Service) is $($svc.Status) - starting it." WARN
                    try { Start-Service -Name $Item.Service -ErrorAction Stop; Write-Log "  Service $($Item.Service) started." OK }
                    catch { $res.Status = 'Failed'; $res.Detail = "Binaries updated to $after, but service $($Item.Service) does not start: $($_.Exception.Message). Check the server log in $($Item.DataDir)\log" }
                }
            }
        }
        else {
            $res.Detail = "Installer exit code $code; postgres.exe still reports $(if ($after) { $after } else { 'unknown' })"
        }
        $lvl = if ($res.Status -eq 'Installed') { 'OK' } else { 'ERROR' }
        Write-Log "  Result: $($res.Status) - $($res.Detail)" $lvl
        if ($res.Status -eq 'Installed') { Write-Log "  Read the release notes for extra steps (e.g. REINDEX) between $($Item.InstalledVersion) and $($Item.Version): $($Item.ReleaseNotes)" WARN }
        if ($res.Status -eq 'Failed' -and $res.Log) { Write-Log "  Installer log: $($res.Log)" ERROR }
    }
    catch {
        $res.Status = 'Failed'; $res.Detail = $_.Exception.Message
        Write-Log "  FAILED $label : $($_.Exception.Message)" ERROR
    }
    return $res
}
#endregion

#region ------------------------------------------------------------------ main
$Script:ExitCode = 0
$osInstalledAny = $false
try {
    foreach ($d in @($LogPath, $StagePath)) { if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d -Force | Out-Null } }
    $stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
    $Script:LogFile = Join-Path $LogPath ('Install_{0}_{1}.log' -f $env:COMPUTERNAME, $stamp)

    Write-Host ''
    Write-Host '=====================================================================' -ForegroundColor Cyan
    Write-Host '   Windows + SQL + PostgreSQL + Office Patch Installer  (Step 2 of 2)' -ForegroundColor Cyan
    Write-Host '=====================================================================' -ForegroundColor Cyan
    if ($DryRun) { Write-Host '   DRY RUN - nothing will be installed' -ForegroundColor Yellow }

    # ------------------------------------------------------------ 1. pre-flight
    Write-Log 'Step 1/6  Pre-flight checks' STEP
    if (-not (Test-IsAdmin)) { throw 'This script must run elevated. Right-click PowerShell > "Run as administrator".' }
    if ($env:PROCESSOR_ARCHITEW6432) { throw '32-bit PowerShell detected on 64-bit Windows. Use C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe.' }
    Write-Log "PowerShell : $($PSVersionTable.PSVersion)  -  language mode $($ExecutionContext.SessionState.LanguageMode)"
    Write-Log "Log file   : $Script:LogFile"
    if (-not $Script:FullLanguage) { Write-Log 'Constrained Language Mode detected: script works, but .msp metadata fallback is disabled. Sign/allow-list the script for full functionality.' WARN }
    $pendingAtStart = Test-PendingReboot
    if ($pendingAtStart) { Write-Log 'A reboot is already pending on this machine.' WARN; $Script:RebootRequired = $true }
    Test-MsiPolicy
    $sysDrive = Get-PSDrive -Name $StagePath.Substring(0, 1) -ErrorAction SilentlyContinue
    if ($sysDrive) { Write-Log ("Staging    : $StagePath  ({0} free)" -f (Format-Size $sysDrive.Free)) }

    # ------------------------------------------------------------ 2. detect
    Write-Log 'Step 2/6  Detecting Windows, SQL Server, PostgreSQL and Office' STEP
    $os          = Get-OsInfo
    $dotNet      = Get-DotNetVersion
    $sqlAll      = @(Get-InstalledSql -OsArch $os.Arch)
    $sqlInst     = @($sqlAll | Where-Object { $_.Version -ne 'other' })
    $pgAll       = @(Get-InstalledPostgres)
    $msiProducts = @(Get-InstalledOfficeMsi)
    $mainMsi     = @($msiProducts | Where-Object { -not $_.IsC2RHelper -and -not $_.SystemComponent -and $_.DisplayName })
    $c2r         = Get-InstalledOfficeC2R

    Write-Host ''
    Write-Host '  Windows:' -ForegroundColor White
    Write-Host ("    - {0} {1}  ({2}, {3})" -f $os.Name, $os.Release, $os.Edition, $os.InstallationType)
    Write-Host ("    - Build {0}   Architecture {1}   .NET Framework {2}" -f $os.FullBuild, $os.Arch, $(if ($dotNet) { $dotNet } else { 'not found' }))
    if ($os.Family) { Write-Host ("    - Update family: {0}" -f $Script:FamilyNames[$os.Family]) }
    else { Write-Host ("    - Build {0} is not covered by these scripts" -f $os.Build) -ForegroundColor Yellow }
    if ($sqlAll) {
        Write-Host '  SQL Server instances:' -ForegroundColor White
        foreach ($s in ($sqlAll | Sort-Object Version, Name)) {
            if ($s.Version -eq 'other') {
                Write-Host ('    - {0,-20} {1,-14} {2}  (newer than 2014 - not covered)' -f $s.Name, $s.BuildText, $s.Edition) -ForegroundColor Gray
            }
            else {
                $extra = if ($s.Clustered) { '  CLUSTER' } else { '' }
                Write-Host ('    - {0,-20} {1,-20} {2} SP{3}  build {4}  {5}  {6}{7}' -f $s.Name, $Script:SqlNames[$s.Version], $s.Arch, $s.Sp, $s.BuildText, $s.Edition, $s.Lang, $extra)
            }
        }
    }
    else { Write-Host '  SQL Server: no 2008 - 2014 instance found' -ForegroundColor Gray }
    if ($pgAll) {
        Write-Host '  PostgreSQL (EDB installer):' -ForegroundColor White
        foreach ($g in ($pgAll | Sort-Object Major)) {
            if (-not $g.HasServer) { Write-Host ('    - {0,-8} {1,-4} command-line tools only (no server) - not patched' -f $(if ($g.Version) { $g.Version } else { 'unknown' }), $g.Arch) -ForegroundColor Gray; continue }
            Write-Host ('    - {0,-8} {1,-4} service {2} ({3})  port {4}  data {5}' -f $(if ($g.Version) { $g.Version } else { 'unknown' }), $g.Arch, $g.Service, $g.ServiceStatus, $g.Port, $g.DataDir)
        }
    }
    else { Write-Host '  PostgreSQL: no EDB installation found' -ForegroundColor Gray }
    if ($mainMsi) {
        Write-Host '  MSI-installed Office:' -ForegroundColor White
        foreach ($p in ($mainMsi | Sort-Object Family, DisplayName)) {
            Write-Host ('    - {0,-55} {1,-16} Office {2} {3}' -f $p.DisplayName, $p.Version, $p.Family, $p.Arch)
        }
    }
    if ($c2r) {
        Write-Host '  Click-to-Run Office:' -ForegroundColor White
        Write-Host ("    - Products : {0}" -f $c2r.Products)
        Write-Host ("    - Version  : {0}   Bitness: {1}   Language: {2}" -f $c2r.Version, $c2r.Arch, $c2r.Culture)
        $chText = if ($c2r.Channel) { "$($c2r.Channel)  (from $($c2r.ChannelSource))" } else { 'UNKNOWN' }
        Write-Host ("    - Channel  : {0}" -f $chText)
    }
    if (-not $mainMsi -and -not $c2r) { Write-Host '  Office: not installed' -ForegroundColor Gray }
    Write-Host ''

    # scope: one or more of Windows / SQL / Office
    $scopeSet = @()
    if ($Scope) { $scopeSet = @($Scope) }
    elseif ($Unattended) { $scopeSet = @('All') }
    else {
        # what was found, shown next to each choice
        $winTxt = if ($os.Family) { $Script:FamilyNames[$os.Family] } else { "build $($os.Build) - not covered" }
        $offTxt = @(); if ($mainMsi) { $offTxt += (@($mainMsi | ForEach-Object { "Office $($_.Family) $($_.Arch)" } | Select-Object -Unique) -join ', ') }; if ($c2r) { $offTxt += "Click-to-Run $($c2r.Version)" }
        $offTxt = if ($offTxt) { $offTxt -join ' + ' } else { 'not installed' }
        $sqlTxt = if ($sqlInst) { "$(@($sqlInst).Count) instance(s)" } else { 'not installed' }
        $pgTxt  = if ($pgAll) { "$(@($pgAll).Count) installation(s)" } else { 'not installed' }
        Write-Host '  ---------------------------------------------------------------------' -ForegroundColor White
        Write-Host '   What do you want to patch?' -ForegroundColor White
        Write-Host '  ---------------------------------------------------------------------' -ForegroundColor White
        Write-Host ('   [1] Windows + Office   (recommended)   Windows: {0} | Office: {1}' -f $winTxt, $offTxt) -ForegroundColor Green
        Write-Host ('   [2] Windows only                       {0}' -f $winTxt)
        Write-Host ('   [3] Office only                        {0}' -f $offTxt)
        Write-Host ('   [4] SQL Server only                    {0}' -f $sqlTxt)
        Write-Host ('   [5] PostgreSQL only                    {0}' -f $pgTxt)
        Write-Host  '   [6] Everything found on this machine'
        Write-Host  '   [7] Only show what is missing (report - installs nothing)'
        Write-Host  '   [Q] Quit'
        switch (Read-Choice -Prompt '  Your choice [1]' -Allowed @('1', '2', '3', '4', '5', '6', '7', 'Q') -Default '1') {
            '1' { $scopeSet = @('Windows', 'Office') }
            '2' { $scopeSet = @('Windows') }
            '3' { $scopeSet = @('Office') }
            '4' { $scopeSet = @('SQL') }
            '5' { $scopeSet = @('PostgreSQL') }
            '6' { $scopeSet = @('All') }
            '7' { $scopeSet = @('All'); $DryRun = $true; Write-Host '   REPORT ONLY - nothing will be installed' -ForegroundColor Yellow }
            'Q' { exit 0 }
        }
    }
    if ($scopeSet -contains 'All') { $scopeSet = @('Windows', 'SQL', 'Office', 'PostgreSQL') }
    $doOs     = ($scopeSet -contains 'Windows') -and -not $SkipOs
    $doSql    = ($scopeSet -contains 'SQL') -and -not $SkipSql
    $doOffice = ($scopeSet -contains 'Office')
    $doPg     = ($scopeSet -contains 'PostgreSQL') -and -not $SkipPostgres
    if ($doOs -and -not $os.Family) {
        Write-Log "Windows build $($os.Build) is not covered (supported: Server 2012 9200, 2012 R2 9600, 17763, 19044, 19045, 22621/22631, 26100/26200) - Windows patching skipped." WARN
        $doOs = $false
    }
    if ($doSql -and -not $sqlInst) { Write-Log 'No SQL Server 2008 - 2014 instance installed - SQL patching skipped.'; $doSql = $false }
    if ($doOffice -and -not ($mainMsi -or $c2r)) { Write-Log 'No Microsoft Office installed - Office patching skipped.'; $doOffice = $false }
    if ($doPg -and -not $pgAll) { Write-Log 'No PostgreSQL (EDB installer) installation found - PostgreSQL patching skipped.'; $doPg = $false }
    if (-not $doOs -and -not $doSql -and -not $doPg -and -not $doOffice) { Write-Log 'Nothing to patch with the chosen scope.' WARN; exit 0 }
    $scopeText = @(); if ($doOs) { $scopeText += 'Windows' }; if ($doSql) { $scopeText += 'SQL Server' }; if ($doPg) { $scopeText += 'PostgreSQL' }; if ($doOffice) { $scopeText += 'Office' }
    Write-Log ("Scope: {0}" -f ($scopeText -join ' + '))

    $hasEsu = $null
    if ($doOs -and $Script:PublicEnd.ContainsKey($os.Family)) {
        $hasEsu = Test-EsuLicence
        $pe = '{0:MMM-yyyy}' -f $Script:PublicEnd[$os.Family]
        if ($hasEsu -eq $true)      { Write-Log 'ESU licence: ACTIVE - Extended Security Updates can be installed.' OK }
        elseif ($hasEsu -eq $false) { Write-Log "ESU licence: none - only updates up to $pe apply." WARN }
        else                        { Write-Log 'ESU licence: could not be checked (WMI blocked) - will try the newest update and fall back to the last public one.' WARN }
    }

    # ------------------------------------------------------------ 3. patch source
    Write-Log 'Step 3/6  Connecting to the patch source' STEP
    $lastFile = Join-Path $env:ProgramData 'OfficePatching\last-source.txt'
    if (-not $SourcePath) {
        if ($Unattended) { throw '-SourcePath is required with -Unattended.' }
        # offer the folder used last time and any patch folder found on a local / USB disk
        $offer = @()
        if (Test-Path -LiteralPath $lastFile) { $l = ([string](Get-Content -LiteralPath $lastFile -TotalCount 1)).Trim(); if ($l) { $offer += [pscustomobject]@{ Path = $l; Note = 'used last time' } } }
        foreach ($d in @(Get-PSDrive -PSProvider FileSystem -ErrorAction SilentlyContinue | Where-Object { $_.Root -match '^[A-Z]:\\$' })) {
            foreach ($cand in @((Join-Path $d.Root 'OfficePatches'), $d.Root)) {
                if ((Test-Path -LiteralPath (Join-Path $cand 'manifest.json')) -and -not @($offer | Where-Object { $_.Path.TrimEnd('\') -ieq $cand.TrimEnd('\') })) {
                    $offer += [pscustomobject]@{ Path = $cand.TrimEnd('\'); Note = "found on drive $($d.Name):" }
                }
            }
        }
        Write-Host ''
        Write-Host '   Where are the patches?' -ForegroundColor White
        $allowed = @(); $n = 0
        foreach ($o in $offer) { $n++; $allowed += [string]$n; Write-Host ('   [{0}] {1,-50} ({2})' -f $n, $o.Path, $o.Note) }
        $nShare = $n + 1; $nLocal = $n + 2
        Write-Host ('   [{0}] Another network share   (e.g. \\fileserver\Patches\OfficePatches)' -f $nShare)
        Write-Host ('   [{0}] Another local folder    (e.g. D:\OfficePatches)' -f $nLocal)
        $allowed += [string]$nShare; $allowed += [string]$nLocal
        $pick = Read-Choice -Prompt '  Your choice [1]' -Allowed $allowed -Default '1'
        if ([int]$pick -le $offer.Count) { $SourcePath = $offer[[int]$pick - 1].Path }
        else {
            do {
                $SourcePath = (Read-Host '  Path to the folder that contains manifest.json').Trim().Trim('"')
                if ([int]$pick -eq $nShare -and $SourcePath -and $SourcePath -notmatch '^\\\\') { Write-Host '  A share path must start with \\' -ForegroundColor Yellow; $SourcePath = '' }
            } until ($SourcePath)
        }
    }
    $root = Connect-PatchSource -Path $SourcePath
    # the folder may be a higher level of the share: find the patch folder(s) below it
    if (-not (Test-Path -LiteralPath (Join-Path $root 'manifest.json'))) {
        Write-Log "No manifest.json directly in $root - searching its sub-folders ..."
        $cands = @(Find-PatchRoots -Root $root)
        if ($cands.Count -eq 1) {
            $root = $cands[0].Path
            Write-Log "Patch folder found: $root" OK
        }
        elseif ($cands.Count -gt 1) {
            if ($Unattended) {
                $root = $cands[0].Path
                Write-Log ("{0} patch folders found - using the newest: {1}" -f $cands.Count, $root) WARN
            }
            else {
                Write-Host ''
                Write-Host ("   {0} patch folders found - which one?" -f $cands.Count) -ForegroundColor White
                $allowed = @()
                for ($k = 0; $k -lt $cands.Count; $k++) {
                    $allowed += [string]($k + 1)
                    Write-Host ('   [{0}] {1,-60} downloaded {2:yyyy-MM-dd}{3}' -f ($k + 1), $cands[$k].Path, $cands[$k].Created, $(if ($k -eq 0) { '  (newest)' } else { '' }))
                }
                $pick = Read-Choice -Prompt '  Your choice [1]' -Allowed $allowed -Default '1'
                $root = $cands[[int]$pick - 1].Path
            }
        }
        if ($root -ne $SourcePath.TrimEnd('\')) { $SourcePath = $root }
    }
    try { Set-Content -LiteralPath $lastFile -Value $SourcePath -Encoding UTF8 } catch { }     # path only - never a password
    if (-not (Test-Path -LiteralPath (Join-Path $root 'manifest.json'))) {
        Write-Log "No manifest.json in $root - folders will be scanned instead (is this the folder Script 1 created?)." WARN
    }

    # ------------------------------------------------------------ 4. plan
    Write-Log 'Step 4/6  Working out what this machine is missing' STEP

    $osPlan = @()
    if ($doOs) {
        $osEntries = @(Import-OsSet -Root $root)
        if (-not @($osEntries | Where-Object { $_.Family -eq $os.Family -and $_.Arch -eq $os.Arch })) {
            Write-Log ("The patch source has no Windows updates for {0} {1}. Download them with Script 1 (row '{0}')." -f $Script:FamilyNames[$os.Family], $os.Arch) WARN
        }
        $osState = Get-InstalledOsUpdateState
        $pendTxt = ''
        if ($os.Build -ge 10240 -and $osState.PendingRollupUbr -gt $os.Ubr) { $pendTxt = "; build .$($osState.PendingRollupUbr) is installed and waiting for a reboot" }
        Write-Log ("Windows: running build {0}; {1} update KB(s) recorded{2}" -f $os.FullBuild, $osState.KBs.Count, $pendTxt)
        if ($os.Family -eq 'WS2012R2' -and $osState.CbsOk -and -not $osState.KBs.ContainsKey('2919355')) {
            Write-Log 'KB2919355 (the April 2014 update) is not installed. Every later Server 2012 R2 update requires it - install it first from your original media or WSUS.' WARN
        }
        $osPlan = @(New-OsPlan -Entries $osEntries -Os $os -State $osState -DotNet $dotNet -HasEsu $hasEsu)
        if ($osPlan) { Write-Log ('Windows plan: ' + (($osPlan | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join '  ')) }
        if (@($osPlan | Where-Object { $_.Status -eq 'PendingReboot' })) { Write-Log 'Some Windows updates are installed but need a reboot to finish.' WARN; $Script:RebootRequired = $true }
    }

    $sqlPlan = @()
    if ($doSql) {
        $sqlEntries = @(Import-SqlSet -Root $root)
        $sqlKbs     = Get-InstalledSqlKbs
        $sqlPlan    = @(New-SqlPlan -Entries $sqlEntries -Instances $sqlInst -InstalledKbs $sqlKbs)
        if ($sqlPlan) { Write-Log ('SQL Server plan: ' + (($sqlPlan | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join '  ')) }
    }

    $pgPlan = @()
    if ($doPg) {
        $pgEntries = @(Import-PgSet -Root $root)
        $pgPlan    = @(New-PgPlan -Entries $pgEntries -Installs $pgAll)
        if ($pgPlan) { Write-Log ('PostgreSQL plan: ' + (($pgPlan | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join '  ')) }
        foreach ($p in @($pgPlan | Where-Object { $_.Status -eq 'NoSource' -or $_.Status -eq 'Manual' })) { Write-Log "PostgreSQL $($p.InstalledVersion): $($p.Reason)" WARN }
    }

    $msiPlan = @(); $c2rPlan = $null
    if ($doOffice) {
        if (-not $Mode) {
            if ($Unattended -or -not ($mainMsi -and -not $SkipMsi)) { $Mode = 'Latest' }
            else {
                Write-Host '  Office MSI install mode:'
                Write-Host '    [1] Newest applicable patch per component  (recommended - patches are cumulative, fastest)'
                Write-Host '    [2] Every applicable patch, oldest first   (slow; for audits that check each KB)'
                $Mode = if ((Read-Choice -Prompt '  Choose 1 or 2' -Allowed @('1', '2') -Default '1') -eq '2') { 'All' } else { 'Latest' }
            }
        }
        if ($mainMsi -and -not $SkipMsi) {
            $entries    = @(Import-PatchSet -Root $root)
            $patchState = Get-InstalledMsiPatchState
            Write-Log ("Installed Office MSI patches found in registry: {0}" -f $patchState.Squished.Count)
            $msiPlan = @(New-MsiPlan -Entries $entries -Products $msiProducts -PatchState $patchState -PlanMode $Mode)
            if ($msiPlan) { Write-Log ('Office MSI plan: ' + (($msiPlan | Group-Object Status | ForEach-Object { "$($_.Name)=$($_.Count)" }) -join '  ')) }
            else { Write-Log 'No Office MSI patches in the source match the installed Office version/bitness.' WARN }
        }
        if ($c2r -and -not $SkipC2R) {
            $c2rPlan = New-C2RPlan -Installed $c2r -Sources @(Get-C2RSource -Root $root)
            Write-Log ("Office C2R plan: {0} - {1}" -f $c2rPlan.Status, $c2rPlan.Reason)
        }
    }

    # full plan to CSV
    $planCsv  = Join-Path $LogPath ('Plan_{0}_{1}.csv' -f $env:COMPUTERNAME, $stamp)
    $planRows = @()
    $planRows += @($osPlan | ForEach-Object {
        [pscustomobject]@{ Type = 'Windows'; Status = $_.Status; KB = $_.KB; Component = $_.Kind; Product = $_.Family; Arch = $_.Arch
            Date = $_.Date.ToString('yyyy-MM-dd'); File = $_.PrimaryFile; Reason = $_.Reason; Path = $_.RelativeDir } })
    $planRows += @($sqlPlan | ForEach-Object {
        [pscustomobject]@{ Type = 'SQL Server'; Status = $_.Status; KB = $_.KB; Component = ('{0} SP{1} {2}' -f $_.Kind, $_.SpLevel, $_.Branch).Trim()
            Product = "$($Script:SqlNames[$_.Version]) [$($_.Instances)]"; Arch = $_.Arch; Date = $_.Date.ToString('yyyy-MM-dd')
            File = $(if ($_.TargetVersion) { "build $($_.TargetVersion)" } else { $_.PrimaryFile }); Reason = $_.Reason; Path = $_.RelativeDir } })
    $planRows += @($pgPlan | ForEach-Object {
        [pscustomobject]@{ Type = 'PostgreSQL'; Status = $_.Status; KB = ''; Component = "Patch release $($_.Version)"
            Product = "PostgreSQL $($_.Major) [$($_.Service)]"; Arch = 'x64'; Date = ''; File = $_.FileName; Reason = $_.Reason; Path = $_.RelativePath } })
    $planRows += @($msiPlan | ForEach-Object {
        [pscustomobject]@{ Type = 'Office MSI'; Status = $_.Status; KB = $_.KB; Component = $_.Component; Product = "Office $($_.Family)"; Arch = $_.Arch
            Date = $_.Date.ToString('yyyy-MM-dd'); File = $_.PatchName; Reason = $_.Reason; Path = $_.RelativePath } })
    if ($c2rPlan) {
        $planRows += [pscustomobject]@{ Type = 'Office C2R'; Status = $c2rPlan.Status; KB = ''; Component = 'All apps'; Product = $c2rPlan.Installed.Channel
            Arch = $c2rPlan.Installed.Arch; Date = ''; File = $(if ($c2rPlan.Source) { $c2rPlan.Source.Version } else { '' }); Reason = $c2rPlan.Reason; Path = '' }
    }
    if ($planRows) { $planRows | Export-Csv -LiteralPath $planCsv -NoTypeInformation -Encoding UTF8; Write-Log "Full plan saved: $planCsv" }

    # ------------------------------------------------------------ 5. choose
    # Order: SQL first (SQL setup refuses to run once a reboot is pending, which Windows updates
    # cause), then PostgreSQL, then Windows SSU -> cumulative -> .NET, then Office MSI, then Office C2R.
    $work = @()
    foreach ($k in @('SP', 'CU', 'SEC')) { $work += @($sqlPlan | Where-Object { $_.Kind -eq $k -and $_.Status -eq 'Needed' } | Sort-Object Version, Arch) }
    $work += @($pgPlan | Where-Object { $_.Status -eq 'Needed' })
    foreach ($k in @('SSU', 'LCU', 'DotNet')) { $work += @($osPlan | Where-Object { $_.Kind -eq $k -and $_.Status -eq 'Needed' }) }
    $work += @($msiPlan | Where-Object { $_.Status -eq 'Needed' })
    if ($c2rPlan -and $c2rPlan.Status -eq 'Needed') { $work += $c2rPlan }

    if (-not $work) {
        Write-Log 'This machine already has everything available in the patch source. Nothing to install.' OK
        if ($Script:RebootRequired) { Write-Log 'A reboot is still pending to finish earlier updates.' WARN; $Script:ExitCode = 3010 }
        exit $Script:ExitCode
    }

    Write-Host ''
    Write-Host '  #    Type     KB         Component              Product      Arch   Date        Size' -ForegroundColor White
    Write-Host '  ---  -------  ---------  ---------------------  -----------  -----  ----------  --------'
    for ($i = 0; $i -lt $work.Count; $i++) {
        $w = $work[$i]
        if ($w.Type -eq 'SQL') {
            $comp = switch ($w.Kind) { 'SP' { "Service Pack $($w.SpLevel)" } 'CU' { 'Cumulative (bugfix)' } default { "Security $($w.Branch)" } }
            Write-Host ('  {0,-4} SQL      {1,-9}  {2,-21}  {3,-11}  {4,-5}  {5:yyyy-MM-dd}  {6}' -f ($i + 1), "KB$($w.KB)", $comp, "SQL $($w.Version)", $w.Arch, $w.Date, (Format-Size $w.SizeBytes)) -ForegroundColor Magenta
        }
        elseif ($w.Type -eq 'PG') {
            Write-Host ('  {0,-4} PgSQL    {1,-9}  {2,-21}  {3,-11}  {4,-5}  {5,-10}  {6}' -f ($i + 1), '-', "$($w.InstalledVersion) -> $($w.Version)", "PG $($w.Major)", 'x64', '', (Format-Size $w.SizeBytes)) -ForegroundColor Green
        }
        elseif ($w.Type -eq 'OS') {
            $comp = switch ($w.Kind) { 'LCU' { 'Cumulative / rollup' } 'SSU' { 'Servicing stack' } default { ".NET $($w.DotNetTag)" } }
            Write-Host ('  {0,-4} Windows  {1,-9}  {2,-21}  {3,-11}  {4,-5}  {5:yyyy-MM-dd}  {6}' -f ($i + 1), "KB$($w.KB)", $comp, $w.Family, $w.Arch, $w.Date, (Format-Size $w.SizeBytes)) -ForegroundColor DarkYellow
        }
        elseif ($w.Type -eq 'MSI') {
            $comp = if ($w.Component) { $w.Component } else { $w.PatchName }
            Write-Host ('  {0,-4} Office   {1,-9}  {2,-21}  {3,-11}  {4,-5}  {5:yyyy-MM-dd}  {6}' -f ($i + 1), $(if ($w.KB) { "KB$($w.KB)" } else { '-' }), $comp, "Office$($w.Family)", $w.Arch, $w.Date, (Format-Size $w.SizeBytes))
        }
        else {
            Write-Host ('  {0,-4} Office   {1,-9}  {2,-21}  {3,-11}  {4,-5}  {5,-10}  {6}' -f ($i + 1), '-', "$($w.Installed.Version) -> $($w.Source.Version)", 'C2R', $w.Installed.Arch, '', (Format-Size $w.Source.SizeBytes)) -ForegroundColor DarkCyan
        }
    }
    foreach ($f in @($work | Where-Object { $_.Type -in @('OS', 'SQL') -and $_.Fallback })) { Write-Host "       (KB$($f.KB): $($f.Reason))" -ForegroundColor Gray }
    Write-Host ''

    if ($DryRun) { Write-Log "Dry run: $($work.Count) item(s) would be installed. See $planCsv" OK; exit 0 }
    if (-not $Unattended) {
        Write-Host '  [I] Install all items listed above'
        Write-Host '  [S] Select which items to install'
        Write-Host '  [R] Report only (plan already saved to CSV) and exit'
        Write-Host '  [Q] Quit'
        switch (Read-Choice -Prompt '  Choice' -Allowed @('I', 'S', 'R', 'Q') -Default 'I') {
            'S' {
                $pick = Read-MultiSelection -Prompt '  Item numbers (e.g. 1,3,5-8 or A)' -Max $work.Count
                if ($pick -contains -1) { Write-Log 'Quit by user.' WARN; exit 0 }
                $work = @($pick | ForEach-Object { $work[$_ - 1] })
            }
            'R' { Write-Log "Report only. Plan: $planCsv" OK; exit 0 }
            'Q' { Write-Log 'Quit by user.' WARN; exit 0 }
        }
    }

    # ------------------------------------------------------------ 6. install
    Write-Log ("Step 5/6  Installing {0} item(s)" -f $work.Count) STEP

    # SQL: setup refuses to run while a reboot is pending
    $sqlWork = @($work | Where-Object { $_.Type -eq 'SQL' })
    $sqlBlocked = $null
    if ($sqlWork) {
        if ($pendingAtStart) {
            Write-Log 'A reboot is pending. SQL Server setup normally refuses to run until the machine restarts.' WARN
            $tryAnyway = $false
            if (-not $Unattended) { $tryAnyway = Read-YesNo '  Try the SQL Server updates anyway? (No = defer them: reboot, then run this script again)' $false }
            if (-not $tryAnyway) { $sqlBlocked = 'A reboot was pending before this run - reboot, then run this script again' }
        }
        if (-not $sqlBlocked) {
            $names = (@($sqlWork | ForEach-Object { $_.Instances } | Select-Object -Unique) -join '; ')
            Write-Log "SQL Server services of these instances will be stopped and restarted: $names" WARN
            if (-not $Unattended -and -not (Read-YesNo '  Continue with the SQL Server updates now (short downtime)?' $true)) {
                $sqlBlocked = 'Skipped by user'
            }
        }
    }

    # PostgreSQL: the service restarts - confirm once
    $pgBlocked = $null
    $pgWork = @($work | Where-Object { $_.Type -eq 'PG' })
    if ($pgWork) {
        $svcs = (@($pgWork | ForEach-Object { $_.Service }) -join ', ')
        Write-Log "PostgreSQL services will be stopped and restarted: $svcs (data directories and settings are kept). Take a backup first if you have none." WARN
        if (-not $Unattended -and -not (Read-YesNo '  Continue with the PostgreSQL updates now (short downtime)?' $true)) { $pgBlocked = 'Skipped by user' }
    }

    $osWork = @($work | Where-Object { $_.Type -eq 'OS' })
    if ($osWork) {
        $osBytes = 0; foreach ($w in $osWork) { $osBytes += $w.SizeBytes }
        $cFree = (Get-PSDrive -Name $env:SystemDrive.Substring(0, 1) -ErrorAction SilentlyContinue).Free
        if ($cFree -and $cFree -lt ($osBytes * 3 + 10GB)) {
            Write-Log ("Low disk space on {0}: {1} free; Windows updates of {2} typically need about {3}." -f $env:SystemDrive, (Format-Size $cFree), (Format-Size $osBytes), (Format-Size ($osBytes * 3 + 10GB))) WARN
        }
        if ($pendingAtStart) {
            Write-Log 'A reboot was already pending before this run. Windows updates may fail until you reboot.' WARN
            if (-not $Unattended -and -not (Read-YesNo '  Continue with Windows updates anyway?' $true)) { $work = @($work | Where-Object { $_.Type -ne 'OS' }); $osWork = @() }
        }
        if ($osWork -and -not (Initialize-ServicingService)) {
            Write-Log 'Windows updates skipped because the Windows Modules Installer service stays disabled.' WARN
            $work = @($work | Where-Object { $_.Type -ne 'OS' })
        }
    }
    if (@($work | Where-Object { $_.Type -eq 'MSI' -or $_.Type -eq 'C2R' })) {
        if (-not (Confirm-OfficeAppsClosed)) { Write-Log 'Aborted by user (Office apps still open).' WARN; exit 1 }
    }
    if (-not $work) { Write-Log 'Nothing left to install.' WARN; exit 0 }

    $total = $work.Count; $n = 0
    $began = Get-Date
    foreach ($w in $work) {
        $n++
        $label = switch ($w.Type) {
            'SQL'   { "$($Script:SqlNames[$w.Version]) $($w.Kind) KB$($w.KB)" }
            'PG'    { "PostgreSQL $($w.InstalledVersion) -> $($w.Version)" }
            'OS'    { "Windows $($w.Kind) KB$($w.KB)" }
            'MSI'   { "Office KB$($w.KB) $($w.PatchName)" }
            default { "Office Click-to-Run $($w.Source.Version)" }
        }
        Write-Progress -Id 1 -Activity 'Windows + SQL + Office patching' -Status ("[{0}/{1}] {2}" -f $n, $total, $label) -PercentComplete ([int](100 * ($n - 1) / $total))
        Write-Log ("[{0}/{1}] {2}" -f $n, $total, $label) STEP

        if ($w.Type -eq 'SQL') {
            if ($sqlBlocked) {
                $Script:Results += [pscustomobject]@{ Type = 'SQL'; Item = $label; KB = $w.KB; Status = 'Deferred'; ExitCode = $null; Detail = $sqlBlocked; Log = '' }
                Write-Log "  Deferred: $sqlBlocked" WARN
                continue
            }
            $r = Install-SqlUpdate -Item $w
            if ($r.Status -ne 'Installed' -and $r.Status -ne 'Deferred' -and $w.Fallback) {
                Write-Log "  KB$($w.KB) was not applied - trying the other servicing branch, KB$($w.Fallback.KB)." WARN
                $first = $r
                $r = Install-SqlUpdate -Item $w.Fallback
                if ($r.Status -eq 'Installed') { $first.Status = 'NotApplicable'; $first.Detail = "Other branch - installed KB$($w.Fallback.KB) instead. $($first.Detail)" }
                $Script:Results += $first
            }
            $Script:Results += $r
            # after a SQL reboot request (or a failed service pack) the next SQL step cannot run now
            if ($r.Status -eq 'Deferred' -or ($r.Status -eq 'Installed' -and [string]$r.ExitCode -eq '3010')) {
                $sqlBlocked = 'The previous SQL step needs a reboot first - reboot, then run this script again'
            }
            elseif ($r.Status -eq 'Failed' -and $w.Kind -eq 'SP') {
                $sqlBlocked = "Service Pack KB$($w.KB) failed - the security update needs it first"
            }
        }
        elseif ($w.Type -eq 'PG') {
            if ($pgBlocked) {
                $Script:Results += [pscustomobject]@{ Type = 'PostgreSQL'; Item = $label; KB = ''; Status = 'Deferred'; ExitCode = $null; Detail = $pgBlocked; Log = '' }
                Write-Log "  Deferred: $pgBlocked" WARN
                continue
            }
            $Script:Results += Install-PgUpdate -Item $w
        }
        elseif ($w.Type -eq 'OS') {
            $r = Install-OsUpdate -Item $w
            if ($r.Status -ne 'Installed' -and $w.Fallback) {
                Write-Log "  Trying the last public (non-ESU) update KB$($w.Fallback.KB) instead (the ESU update was refused)." WARN
                $refused = $r
                $r = Install-OsUpdate -Item $w.Fallback
                if ($r.Status -eq 'Installed') { $refused.Status = 'NotApplicable'; $refused.Detail = "Refused (no ESU?) - installed KB$($w.Fallback.KB) instead. $($refused.Detail)" }
                $Script:Results += $refused
            }
            if ($r.Status -eq 'Installed') { $osInstalledAny = $true }
            $Script:Results += $r
        }
        elseif ($w.Type -eq 'MSI') { $Script:Results += Install-MsiPatch -Item $w }
        else                       { $Script:Results += Update-C2ROffice -Plan $w }
    }
    Write-Progress -Id 1 -Activity 'Windows + SQL + Office patching' -Completed

    # ------------------------------------------------------------ summary
    Write-Log 'Step 6/6  Summary' STEP
    $ok   = @($Script:Results | Where-Object { $_.Status -eq 'Installed' }).Count
    $na   = @($Script:Results | Where-Object { $_.Status -eq 'NotApplicable' }).Count
    $def  = @($Script:Results | Where-Object { $_.Status -eq 'Deferred' }).Count
    $bad  = @($Script:Results | Where-Object { $_.Status -in @('Failed', 'Timeout') }).Count
    $Script:Results | Format-Table -Property Type, Item, Status, ExitCode, Detail -AutoSize -Wrap | Out-String -Width 220 | Write-Host
    $reportCsv = Join-Path $LogPath ('Result_{0}_{1}.csv' -f $env:COMPUTERNAME, $stamp)
    $Script:Results | Export-Csv -LiteralPath $reportCsv -NoTypeInformation -Encoding UTF8
    Write-Log ("Installed: {0}   Not applicable: {1}   Deferred: {2}   Failed: {3}   Duration: {4:hh\:mm\:ss}" -f $ok, $na, $def, $bad, ((Get-Date) - $began)) $(if ($bad) { 'WARN' } else { 'OK' })
    Write-Log "Result report: $reportCsv"
    $rebootDef = @($Script:Results | Where-Object { $_.Status -eq 'Deferred' -and [string]$_.Detail -match 'reboot' }).Count
    if ($rebootDef) { Write-Log 'Deferred items need a reboot first: restart the machine, then run this script again - it continues where it stopped.' WARN; $Script:RebootRequired = $true }
    elseif ($def) { Write-Log 'Deferred items were skipped by you - run this script again when ready.' WARN }
    if ($osInstalledAny) { Write-Log 'The new Windows build becomes active after the reboot - run this script again afterwards to confirm nothing is missing.' }
    if ($doSql) {
        foreach ($s in @(Get-InstalledSql -OsArch $os.Arch | Where-Object { $_.Version -ne 'other' })) {
            Write-Log ("SQL instance {0}: SP{1}, build {2}" -f $s.Name, $s.Sp, $s.BuildText)
        }
    }
    if ($doPg) {
        foreach ($g in @(Get-InstalledPostgres)) { Write-Log ("PostgreSQL {0} ({1}): service {2}" -f $g.Version, $g.Id, $g.ServiceStatus) }
    }
    if ($c2r -and $doOffice) { $after = Get-InstalledOfficeC2R; if ($after) { Write-Log "Click-to-Run version now: $($after.Version)" } }

    if ($bad) { $Script:ExitCode = 1 }
    elseif ($Script:RebootRequired) { $Script:ExitCode = 3010 }

    if ($Script:RebootRequired) {
        Write-Log 'A REBOOT IS REQUIRED to complete patching.' WARN
        if (-not $Unattended -and (Read-YesNo '  Restart the computer now?' $false)) {
            Write-Log 'Restarting in 60 seconds (shutdown /a to cancel)...' WARN
            & "$env:SystemRoot\System32\shutdown.exe" /r /t 60 /c 'Windows/SQL/Office patching complete - restarting' /d p:2:17
        }
    }
}
catch {
    $Script:ExitCode = 1
    Write-Log "FATAL: $($_.Exception.Message)" ERROR
    if ($_.ScriptStackTrace) { Write-Log $_.ScriptStackTrace ERROR }
}
finally {
    Write-Progress -Id 1 -Activity 'Windows + SQL + Office patching' -Completed
    Write-Progress -Id 2 -Activity 'Windows + SQL + Office patching' -Completed
    if ($Script:TiWasDisabled) {
        if ($osInstalledAny) {
            Write-Log 'Windows Modules Installer was set to Manual. Leave it until the reboot has finished installing, then set it back to Disabled.' WARN
        }
        else {
            Set-Service -Name 'TrustedInstaller' -StartupType Disabled -ErrorAction SilentlyContinue
            Write-Log 'Windows Modules Installer set back to Disabled (no Windows update was installed).'
        }
    }
    if (-not $KeepStage -and -not $Script:KeepStageForce -and (Test-Path -LiteralPath $StagePath)) {
        Remove-Item -LiteralPath $StagePath -Recurse -Force -ErrorAction SilentlyContinue
        Write-Log 'Local staging folder cleaned up.'
    }
    if ($Script:MappedDrive) {
        Remove-PSDrive -Name $Script:MappedDrive -Force -ErrorAction SilentlyContinue
        Write-Log 'Share connection closed.'
    }
    if ($Script:LogFile) { Write-Host "  Log: $Script:LogFile" -ForegroundColor Gray }
}
exit $Script:ExitCode
#endregion
