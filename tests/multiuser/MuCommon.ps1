# Shared helpers for the multi-user (shared data file) tests. Dot-source it:
#   . "$PSScriptRoot\MuCommon.ps1"
# Windows PowerShell 5.1, 64-bit (the same bitness as Office). Needs Microsoft Access
# (or the Access database engine) on the PC. See README.md for the whole test.

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'

# The apps under test: the release folder name in Navy-Access-Programs, the data
# file every copy links to, and the short name used for folders and logs.
$script:MuApps = [ordered]@{
    MG    = @{ Release = 'Message-Generator';         Data = 'MessageGenerator_be.accdb' }
    SABER = @{ Release = 'SABER';                     Data = 'SABER_be.accdb' }
    SPM   = @{ Release = 'Submarine-Program-Manager'; Data = 'Submarine-Program-Manager-Data.accdb' }
}

# Access error numbers, grouped the way the kit groups them (modKitLocks).
$script:MuLockCodes    = @(3008, 3009, 3046, 3158, 3186, 3187, 3188, 3197, 3202, 3211, 3212, 3218, 3260, 3261, 3262)
$script:MuNetworkCodes = @(3024, 3040, 3043, 3044, 3045, 3050, 3051)
$script:MuCorruptCodes = @(3049, 3343)

$script:MuLockTries  = 5      # retries after the first try (kit: LOCK_TRIES)
$script:MuLockWaitMs = 120    # first wait, doubling each retry (kit: LOCK_WAIT_MS)

$script:Mu = @{ Engine = $null; Access = $null; AccessPid = 0; Db = $null; DbPath = '' }

function Write-MuLine([string]$text, [string]$color = 'Gray') {
    Write-Host ('[{0:HH:mm:ss}] {1}' -f (Get-Date), $text) -ForegroundColor $color
}

function Get-MuUtcNow { (Get-Date).ToUniversalTime() }
function ConvertTo-MuIso([datetime]$t) { $t.ToUniversalTime().ToString('o') }
function ConvertFrom-MuIso([string]$s) {
    [datetime]::Parse($s, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind).ToUniversalTime()
}
function Get-MuUnixSecond([datetime]$t) {
    $epoch = New-Object DateTime 1970, 1, 1, 0, 0, 0, ([DateTimeKind]::Utc)
    [long][Math]::Floor(($t.ToUniversalTime() - $epoch).TotalSeconds)
}

# Same SQL text rule everywhere: single quotes doubled.
function ConvertTo-MuSql([string]$s) { "'" + $s.Replace("'", "''") + "'" }

# A row's payload is rebuilt by the result check from vm and seq, so a garbled
# page shows up as a payload that doesn't match.
function Get-MuPayload([string]$vm, [long]$seq) {
    $unit = "$vm|$seq|"
    $sb = New-Object Text.StringBuilder
    while ($sb.Length -lt 180) { [void]$sb.Append($unit) }
    $sb.ToString().Substring(0, 180)
}

function Assert-Mu64Bit {
    if (-not [Environment]::Is64BitProcess) {
        throw 'Run this in 64-bit Windows PowerShell (C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe), the same bitness as 64-bit Office.'
    }
}

# The Access database engine: DAO.DBEngine.120 when it is registered for outside
# callers, else a hidden Access instance's own engine (always there with Access).
function Open-MuEngine {
    Assert-Mu64Bit
    if ($script:Mu.Engine) { return $script:Mu.Engine }
    try {
        $script:Mu.Engine = New-Object -ComObject DAO.DBEngine.120
        return $script:Mu.Engine
    } catch { }
    $before = @(Get-Process MSACCESS -ErrorAction SilentlyContinue | ForEach-Object { $_.Id })
    $acc = New-Object -ComObject Access.Application
    $acc.Visible = $false
    $after = @(Get-Process MSACCESS -ErrorAction SilentlyContinue | Where-Object { $before -notcontains $_.Id } | ForEach-Object { $_.Id })
    $script:Mu.Access = $acc
    $script:Mu.AccessPid = 0
    if ($after.Count -eq 1) { $script:Mu.AccessPid = $after[0] }
    $script:Mu.Engine = $acc.DBEngine
    $script:Mu.Engine
}

function Close-MuEngine {
    if ($script:Mu.Db) { try { $script:Mu.Db.Close() } catch { } ; $script:Mu.Db = $null }
    if ($script:Mu.Access) {
        try { $script:Mu.Access.Quit(2) } catch { }
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:Mu.Access) } catch { }
        $script:Mu.Access = $null
    }
    $script:Mu.AccessPid = 0
    if ($script:Mu.Engine) {
        try { [void][Runtime.InteropServices.Marshal]::ReleaseComObject($script:Mu.Engine) } catch { }
        $script:Mu.Engine = $null
    }
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}

# Opens a database shared (not exclusive) unless -Exclusive.
function Open-MuDatabase([string]$path, [switch]$Exclusive, [switch]$ReadOnly) {
    $dbe = Open-MuEngine
    $dbe.OpenDatabase($path, [bool]$Exclusive, [bool]$ReadOnly)
}

# The Access error number behind a PowerShell error record, or 0.
function Get-MuErrorCode($errRecord) {
    $ex = $errRecord
    if ($errRecord -is [Management.Automation.ErrorRecord]) { $ex = $errRecord.Exception }
    $fromCom = $false
    while ($ex) {
        if ($ex -is [Runtime.InteropServices.COMException]) { $fromCom = $true }
        $hr = 0
        try { $hr = [int]$ex.HResult } catch { }
        if (($hr -band 0xFFFF0000) -eq 0x800A0000) { return [int]($hr -band 0xFFFF) }
        $ex = $ex.InnerException
    }
    # DAO's own error list only when the failure came from COM; otherwise it
    # holds an older error that has nothing to do with this one.
    if ($fromCom) {
        try {
            if ($script:Mu.Engine -and $script:Mu.Engine.Errors.Count -gt 0) { return [int]$script:Mu.Engine.Errors.Item(0).Number }
        } catch { }
    }
    0
}

function Get-MuErrorKind([int]$code) {
    if ($script:MuLockCodes -contains $code)    { return 'lock' }
    if ($script:MuNetworkCodes -contains $code) { return 'network' }
    if ($script:MuCorruptCodes -contains $code) { return 'corrupt' }
    'other'
}

# Runs $op, retrying lock errors the kit's way (LockWait). Returns a result:
#   Ok, Kind ('', lock, network, corrupt, other), Code, Message, Retries, Ms
function Invoke-MuWithLockRetry([scriptblock]$op) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $retries = 0
    while ($true) {
        try {
            $value = & $op
            return @{ Ok = $true; Kind = ''; Code = 0; Message = ''; Retries = $retries; Ms = $sw.ElapsedMilliseconds; Value = $value }
        } catch {
            $code = Get-MuErrorCode $_
            $kind = Get-MuErrorKind $code
            if ($kind -eq 'lock' -and $retries -lt $script:MuLockTries) {
                Start-Sleep -Milliseconds ($script:MuLockWaitMs * [Math]::Pow(2, $retries))
                $retries++
                continue
            }
            return @{ Ok = $false; Kind = $kind; Code = $code; Message = $_.Exception.Message; Retries = $retries; Ms = $sw.ElapsedMilliseconds; Value = $null }
        }
    }
}

# Linked-table Connect strings: the file after DATABASE=, for Access links only.
function Get-MuConnectPath([string]$connect) {
    if ([string]::IsNullOrEmpty($connect)) { return '' }
    if ($connect -match '^(?i)ODBC') { return '' }
    $m = [regex]::Match($connect, '(?i)(?:^|;)DATABASE=([^;]+)')
    if ($m.Success) { return $m.Groups[1].Value }
    ''
}

function Set-MuConnectPath([string]$connect, [string]$newPath) {
    [regex]::Replace($connect, '(?i)((?:^|;)DATABASE=)[^;]+', { param($m) $m.Groups[1].Value + $newPath })
}

# Reads and writes retry a few times: another PC may have the file open for a moment.
function Read-MuJson([string]$path) {
    for ($i = 1; ; $i++) {
        try { return (Get-Content -LiteralPath $path -Raw | ConvertFrom-Json) }
        catch { if ($i -ge 10) { throw } ; Start-Sleep -Milliseconds 500 }
    }
}
function Write-MuJson($obj, [string]$path) {
    $dir = Split-Path -Parent $path
    if ($dir -and -not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $tmp = "$path.tmp"
    ($obj | ConvertTo-Json -Depth 8) | Set-Content -LiteralPath $tmp -Encoding UTF8
    for ($i = 1; ; $i++) {
        try { Move-Item -LiteralPath $tmp -Destination $path -Force; break }
        catch { if ($i -ge 10) { throw } ; Start-Sleep -Milliseconds 500 }
    }
}

# One value from a one-row query (Count(*) and the like).
function Get-MuScalar($db, [string]$sql) {
    $rs = $db.OpenRecordset($sql, 4)   # dbOpenSnapshot
    try { if ($rs.EOF) { return $null } ; $rs.Fields.Item(0).Value } finally { $rs.Close() }
}

function Get-MuUserTables($db) {
    $names = @()
    foreach ($td in $db.TableDefs) {
        $n = [string]$td.Name
        if ($n -like 'MSys*' -or $n -like '~*' -or $n -like 'USys*') { continue }
        $names += $n
    }
    $names
}
