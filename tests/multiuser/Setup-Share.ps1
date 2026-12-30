<#
Setup-Share.ps1 - run ONCE on the PC that holds the shared data files (default
VREVIEW-01), in an elevated (Run as administrator) 64-bit Windows PowerShell.

Makes the test share the other PCs link to:

  C:\AccessData                      shared as \\<this PC>\AccessData
    MG\MessageGenerator_be.accdb       each app's data file, copied from its release
    SABER\SABER_be.accdb
    SPM\Submarine-Program-Manager-Data.accdb
    Personnel\                         empty; the kit looks here for Personnel_be.accdb
    _frontends\<App>\<app>.accde       the front end each PC copies locally
    _pristine\<App>\<data file>        untouched copies, to start over from
    _run\                              run settings and every PC's logs

Each data file gets two test tables (zz_mu_probe, zz_mu_counter) that the test
writes to; the apps never read them. These are TEST copies of the seeded
release data, never live data.

The share is made with Offline Files caching turned off (CachingMode None):
a cached copy of an Access data file is a known way to damage it.

  -ReleaseRoot   a folder holding the release folders as in Navy-Access-Programs
                 (Message-Generator\v1.3.0, SABER\v1.6.0, ...); the newest
                 version of each app is used.
  -GrantTo       who may change files on the share (default Everyone). On PCs
                 that aren't in a domain, each PC's user must also be able to
                 sign in to this PC (the same user name and password).
  -OpenFirewall  turns on Windows Firewall's File and Printer Sharing rules here
                 so the other PCs can reach the share.
  -Force         replaces earlier test data files (the _pristine copies are
                 refreshed from the release too).
#>
param(
    [Parameter(Mandatory = $true)][string]$ReleaseRoot,
    [string]$LocalPath = 'C:\AccessData',
    [string]$ShareName = 'AccessData',
    [string]$GrantTo = 'Everyone',
    [string[]]$Apps = @('MG', 'SABER', 'SPM'),
    [switch]$OpenFirewall,
    [switch]$Force
)
. "$PSScriptRoot\MuCommon.ps1"

$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    throw 'Run this in PowerShell opened with Run as administrator (it creates a share).'
}
Assert-Mu64Bit
if (-not (Test-Path -LiteralPath $ReleaseRoot)) { throw "Release folder not found: $ReleaseRoot" }

$unc = "\\$env:COMPUTERNAME\$ShareName"
$summary = [ordered]@{ host = $env:COMPUTERNAME; share = $unc; localPath = $LocalPath; createdAt = (ConvertTo-MuIso (Get-MuUtcNow)); apps = [ordered]@{} }

foreach ($dir in @($LocalPath, "$LocalPath\Personnel", "$LocalPath\_frontends", "$LocalPath\_pristine", "$LocalPath\_run")) {
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Path $dir | Out-Null }
}

foreach ($app in $Apps) {
    if (-not $MuApps.Contains($app)) { throw "Unknown app '$app' (known: $($MuApps.Keys -join ', '))" }
    $def = $MuApps[$app]
    $relDir = Join-Path $ReleaseRoot $def.Release
    if (-not (Test-Path -LiteralPath $relDir)) { throw "No release folder for $app at $relDir" }
    $newest = Get-ChildItem -LiteralPath $relDir -Directory | Where-Object { $_.Name -match '^v\d+(\.\d+){1,3}$' } |
        Sort-Object { [version]($_.Name.Substring(1)) } -Descending | Select-Object -First 1
    if (-not $newest) { throw "No v<version> folder under $relDir" }
    $data = Join-Path $newest.FullName $def.Data
    $fe = @(Get-ChildItem -LiteralPath $newest.FullName -Filter *.accde)
    if (-not (Test-Path -LiteralPath $data)) { throw "$app $($newest.Name): data file $($def.Data) not in the release" }
    if ($fe.Count -ne 1) { throw "$app $($newest.Name): expected one .accde front end, found $($fe.Count)" }

    $appDir = Join-Path $LocalPath $app
    $target = Join-Path $appDir $def.Data
    if ((Test-Path -LiteralPath $target) -and -not $Force) {
        throw "$target already exists. Use -Force to replace the test data file with a fresh copy from the release."
    }
    if (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($target, '.laccdb'))) {
        throw "$target is open somewhere (its .laccdb lock file exists). Close every copy first."
    }
    foreach ($d in @($appDir, "$LocalPath\_frontends\$app", "$LocalPath\_pristine\$app")) {
        if (-not (Test-Path -LiteralPath $d)) { New-Item -ItemType Directory -Path $d | Out-Null }
    }
    Copy-Item -LiteralPath $data -Destination $target -Force
    Copy-Item -LiteralPath $data -Destination (Join-Path "$LocalPath\_pristine\$app" $def.Data) -Force
    Get-ChildItem -LiteralPath "$LocalPath\_frontends\$app" -Filter *.accde | Remove-Item -Force
    Copy-Item -LiteralPath $fe[0].FullName -Destination "$LocalPath\_frontends\$app" -Force

    # The test tables, in this app's data file only.
    $db = Open-MuDatabase $target -Exclusive
    try {
        foreach ($t in @('zz_mu_probe', 'zz_mu_counter')) {
            if ((Get-MuUserTables $db) -contains $t) { $db.Execute("DROP TABLE $t", 128) }
        }
        $db.Execute('CREATE TABLE zz_mu_probe (id COUNTER CONSTRAINT pk_zz_mu_probe PRIMARY KEY, run_id TEXT(40) NOT NULL, vm TEXT(40) NOT NULL, seq LONG NOT NULL, wrote_at DATETIME, payload TEXT(200))', 128)
        $db.Execute('CREATE UNIQUE INDEX ux_zz_mu_probe ON zz_mu_probe (run_id, vm, seq)', 128)
        $db.Execute('CREATE TABLE zz_mu_counter (run_id TEXT(40) NOT NULL, kind TEXT(20) NOT NULL, n LONG NOT NULL, ver LONG NOT NULL, last_vm TEXT(40), CONSTRAINT pk_zz_mu_counter PRIMARY KEY (run_id, kind))', 128)
        $tables = @(Get-MuUserTables $db)
    } finally { $db.Close() }
    Close-MuEngine

    $summary.apps[$app] = [ordered]@{
        release = "$($def.Release)\$($newest.Name)"; data = "$unc\$app\$($def.Data)"
        frontEnd = "$unc\_frontends\$app\$($fe[0].Name)"; tables = $tables.Count
    }
    Write-MuLine "$app $($newest.Name): data file and front end ready ($($tables.Count) tables)" 'Green'
}

# NTFS: Modify for $GrantTo on the folder and everything in it (the lock file
# .laccdb is created and deleted next to each data file, so users need both).
& icacls.exe $LocalPath /grant "$($GrantTo):(OI)(CI)M" /T /C /Q | Out-Null
if ($LASTEXITCODE -ne 0) { throw "icacls could not grant Modify on $LocalPath to $GrantTo" }

$share = Get-SmbShare -Name $ShareName -ErrorAction SilentlyContinue
if ($share -and $share.Path -ne $LocalPath) { throw "A share named $ShareName already points at $($share.Path). Pick another -ShareName." }
if (-not $share) {
    New-SmbShare -Name $ShareName -Path $LocalPath -ChangeAccess $GrantTo -CachingMode None -Description 'Access multi-user test (test data only)' | Out-Null
    Write-MuLine "Shared $LocalPath as $unc (change access: $GrantTo, offline caching off)" 'Green'
} else {
    Set-SmbShare -Name $ShareName -CachingMode None -Force
    Grant-SmbShareAccess -Name $ShareName -AccountName $GrantTo -AccessRight Change -Force | Out-Null
    Write-MuLine "$unc already shared; offline caching turned off, change access for $GrantTo" 'Green'
}

if ($OpenFirewall) {
    # '@FirewallAPI.dll,-28502' is File and Printer Sharing in every Windows language.
    Enable-NetFirewallRule -Group '@FirewallAPI.dll,-28502'
    Write-MuLine 'Firewall: File and Printer Sharing turned on' 'Green'
}

$smb = Get-SmbServerConfiguration
$summary.smb = [ordered]@{}
foreach ($p in @('EnableSMB1Protocol', 'EnableSMB2Protocol', 'EnableLeasing', 'EnableOplocks')) {
    $prop = $smb.PSObject.Properties[$p]
    if ($prop) { $summary.smb[$p] = $prop.Value }
}
$summary.grantTo = $GrantTo
Write-MuJson $summary "$LocalPath\_run\share.json"
Write-MuLine "Share ready: $unc (details in $unc\_run\share.json)" 'Green'
