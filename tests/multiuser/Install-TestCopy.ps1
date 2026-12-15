<#
Install-TestCopy.ps1 - run on EVERY PC in the test (the share's own PC too),
in 64-bit Windows PowerShell. No administrator rights needed.

  1. Checks this PC can reach the share: the path, writing and deleting a file,
     the SMB version, and how far this PC's clock is from the share's.
  2. Copies each app's front end from \\<host>\AccessData\_frontends\<App> to
     C:\MUTest\<App> (one copy per PC, as users get it: never run two people
     from one front end file).
  3. Points every linked table at the share by its \\server path (the UNC path,
     never a mapped drive letter), the way a user's copy would be set up, and
     links the two test tables. Only links to Access data files whose file is on
     the share are changed.
  4. Opens every linked table through the copy to prove the links work.

Writes C:\MUTest\install-<PC>.json and a copy to the share's _run folder.
Waits up to -WaitMinutes for the share to appear, so it can be started before
Setup-Share.ps1 has finished on the host.
#>
param(
    [string]$Share = '\\VREVIEW-01\AccessData',
    [string]$LocalRoot = 'C:\MUTest',
    [string[]]$Apps = @('MG', 'SABER', 'SPM'),
    [int]$WaitMinutes = 30
)
. "$PSScriptRoot\MuCommon.ps1"
Assert-Mu64Bit

$report = [ordered]@{ vm = $env:COMPUTERNAME; share = $Share; at = (ConvertTo-MuIso (Get-MuUtcNow)); checks = [ordered]@{}; apps = [ordered]@{}; problems = @() }
function Add-Problem([string]$text) { $script:report.problems += $text; Write-MuLine "PROBLEM: $text" 'Red' }

# 1. Reach the share.
$deadline = (Get-Date).AddMinutes($WaitMinutes)
while (-not (Test-Path -LiteralPath "$Share\_run\share.json")) {
    if ((Get-Date) -gt $deadline) { throw "Can't reach $Share\_run\share.json after $WaitMinutes minutes. Is Setup-Share.ps1 done on the host, and is File and Printer Sharing allowed there? If Windows says access is denied, sign in to the share once: net use $Share /user:<host>\<user> (type the password yourself)." }
    Write-MuLine "Waiting for $Share (Setup-Share.ps1 on the host) ..." 'Yellow'
    Start-Sleep -Seconds 20
}
$probe = "$Share\_run\reach-$env:COMPUTERNAME.tmp"
Set-Content -LiteralPath $probe -Value 'reach' -Encoding ASCII
$serverTime = (Get-Item -LiteralPath $probe).LastWriteTimeUtc
$skew = [Math]::Round(((Get-MuUtcNow) - $serverTime).TotalSeconds, 1)
Remove-Item -LiteralPath $probe -Force
$report.checks.writeDelete = 'ok'
$report.checks.clockSkewSeconds = $skew
if ([Math]::Abs($skew) -gt 5) { Add-Problem "This PC's clock is $skew s away from the share's. Sync the clocks (w32tm /resync) so the runs start together." }
$hostName = ($Share.TrimStart('\') -split '\\')[0]
$conn = @(Get-SmbConnection -ServerName $hostName -ErrorAction SilentlyContinue)
if ($conn.Count) { $report.checks.smbDialect = [string]$conn[0].Dialect } else { $report.checks.smbDialect = 'unknown' }
Write-MuLine "Share reachable; write/delete ok; clock skew $skew s; SMB $($report.checks.smbDialect)" 'Green'

# Every data file on the share, by file name, for relinking.
$onShare = @{}
foreach ($f in Get-ChildItem -LiteralPath $Share -Recurse -Filter *.accdb -ErrorAction SilentlyContinue) {
    if ($f.FullName -match '\\_(pristine|frontends|run)\\') { continue }
    $onShare[$f.Name.ToLowerInvariant()] = $f.FullName
}

foreach ($app in $Apps) {
    $def = $MuApps[$app]
    $appReport = [ordered]@{ frontEnd = ''; relinked = 0; leftAlone = @(); opened = 0; failed = @() }
    $report.apps[$app] = $appReport
    $src = @(Get-ChildItem -LiteralPath "$Share\_frontends\$app" -Filter *.accde -ErrorAction SilentlyContinue)
    if ($src.Count -ne 1) { Add-Problem "${app}: no front end in $Share\_frontends\$app"; continue }
    $be = "$Share\$app\$($def.Data)"
    if (-not (Test-Path -LiteralPath $be)) { Add-Problem "${app}: data file missing: $be"; continue }

    $dir = Join-Path $LocalRoot $app
    if (-not (Test-Path -LiteralPath $dir)) { New-Item -ItemType Directory -Force -Path $dir | Out-Null }
    $fe = Join-Path $dir $src[0].Name
    if (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($fe, '.laccdb'))) { Add-Problem "${app}: $fe is open. Close it and run this again."; continue }
    Copy-Item -LiteralPath $src[0].FullName -Destination $fe -Force
    $appReport.frontEnd = $fe

    $db = Open-MuDatabase $fe -Exclusive
    try {
        foreach ($td in @($db.TableDefs)) {
            $path = Get-MuConnectPath ([string]$td.Connect)
            if (-not $path) { continue }
            $key = [IO.Path]::GetFileName($path).ToLowerInvariant()
            if ($onShare.ContainsKey($key)) {
                if ($path -ne $onShare[$key]) {
                    $td.Connect = Set-MuConnectPath ([string]$td.Connect) $onShare[$key]
                    $td.RefreshLink()
                }
                $appReport.relinked++
            } else {
                $appReport.leftAlone += "$($td.Name) -> $path"
            }
        }
        foreach ($t in @('zz_mu_probe', 'zz_mu_counter')) {
            if ((Get-MuUserTables $db) -contains $t) { $db.TableDefs.Delete($t) }
            $link = $db.CreateTableDef($t, 0, $t, ";DATABASE=$be")
            $db.TableDefs.Append($link)
        }
    } catch {
        Add-Problem "${app}: couldn't relink $fe ($($_.Exception.Message))"
        continue
    } finally { try { $db.Close() } catch { } }

    # 4. Open every table linked to the share through the copy, the path users take.
    $db = Open-MuDatabase $fe
    try {
        foreach ($td in @($db.TableDefs)) {
            $path = Get-MuConnectPath ([string]$td.Connect)
            if (-not $path) { continue }
            # Only links on the share count; a link left elsewhere (say, the
            # kit's own Personnel file, which the app creates on first start)
            # is the app's business and isn't part of this test.
            if (-not $path.StartsWith($Share, [StringComparison]::OrdinalIgnoreCase)) { continue }
            $r = Invoke-MuWithLockRetry { $rs = $db.OpenRecordset("SELECT TOP 1 * FROM [$($td.Name)]", 4); $rs.Close() }
            if ($r.Ok) { $appReport.opened++ } else { $appReport.failed += "$($td.Name): $($r.Code) $($r.Message)" }
        }
    } finally { $db.Close() }
    Close-MuEngine

    if ($appReport.failed.Count) { Add-Problem "${app}: $($appReport.failed.Count) linked tables didn't open: $($appReport.failed -join '; ')" }
    foreach ($l in $appReport.leftAlone) { Write-MuLine "${app}: link not on the share, left as is: $l" 'Yellow' }
    Write-MuLine "${app}: $fe linked to $be ($($appReport.relinked) links on the share, $($appReport.opened) opened)" 'Green'
}

Write-MuJson $report (Join-Path $LocalRoot "install-$env:COMPUTERNAME.json")
Write-MuJson $report "$Share\_run\install-$env:COMPUTERNAME.json"
if ($report.problems.Count) { Write-MuLine "Install finished with $($report.problems.Count) problem(s)." 'Red'; exit 1 }
Write-MuLine 'Install finished: this PC is ready for the run.' 'Green'
