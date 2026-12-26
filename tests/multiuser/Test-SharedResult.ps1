<#
Test-SharedResult.ps1 - run on the share's PC after a run (Start-HostRun.ps1
runs it for you), in 64-bit Windows PowerShell.

Waits for every PC's logs, then checks each app's data file against them:
  - every row a PC was told was saved is there, once, with its payload intact,
    and no row a PC was told failed is there
  - both shared counters equal the number of saved updates (no lost updates)
  - the PCs really worked at the same time, and (Basic) met write conflicts
  - no "damaged file" errors; every table still opens
  - after everyone has closed the file: the .laccdb lock file is gone, and a
    compacted copy of the data file has the same rows in every table
  - HoldLock: the other PCs met the lock, didn't hang, and carried on within
    15 s of it being released, or of the holder being killed
  - ShareDrop: every PC got going again within 90 s of the share coming back
Writes RESULT.txt and RESULT.json to \\<host>\AccessData\_run\<run>\ and exits 1 on a FAIL.
#>
param(
    [string]$Share = "\\$env:COMPUTERNAME\AccessData",
    [string]$RunId = '',
    [int]$WaitMinutes = 15
)
. "$PSScriptRoot\MuCommon.ps1"
Assert-Mu64Bit

if (-not $RunId) { $RunId = (Read-MuJson "$Share\_run\current.json").runId }
$runDir = "$Share\_run\$RunId"
$run = Read-MuJson "$runDir\run.json"
$apps = @($run.apps)
$vms = @($run.expectVms)
$lines = New-Object Collections.Generic.List[string]
$results = New-Object Collections.Generic.List[object]
$verdict = 'PASS'

function Add-Result([string]$level, [string]$app, [string]$text) {
    $script:results.Add([ordered]@{ level = $level; app = $app; text = $text })
    $script:lines.Add(('{0,-4} {1,-5} {2}' -f $level, $app, $text))
    if ($level -eq 'FAIL') { $script:verdict = 'FAIL' }
    elseif ($level -eq 'WARN' -and $script:verdict -eq 'PASS') { $script:verdict = 'PASS WITH WARNINGS' }
    $color = @{ PASS = 'Green'; WARN = 'Yellow'; FAIL = 'Red'; INFO = 'Gray' }[$level]
    Write-MuLine ('{0} {1}: {2}' -f $level, $app, $text) $color
}

function Get-Ticks($log, [long]$from, [long]$to, [string]$field) {
    $sum = 0
    foreach ($p in $log.timeline.PSObject.Properties) {
        $s = [long]$p.Name
        if ($s -ge $from -and $s -le $to) { $sum += [int]$p.Value.$field }
    }
    $sum
}

function Get-FirstOkAfter($log, [long]$from, [string]$field = 'ok') {
    $best = [long]::MaxValue
    foreach ($p in $log.timeline.PSObject.Properties) {
        $s = [long]$p.Name
        if ($s -ge $from -and [int]$p.Value.$field -gt 0 -and $s -lt $best) { $best = $s }
    }
    $best
}

function Get-TableCounts($db) {
    $c = [ordered]@{}
    foreach ($t in Get-MuUserTables $db) {
        # Tables linked from elsewhere aren't this file's to check.
        if ([string]$db.TableDefs.Item($t).Connect) { continue }
        try { $c[$t] = [long](Get-MuScalar $db "SELECT Count(*) FROM [$t]") } catch { $c[$t] = "ERROR $(Get-MuErrorCode $_): $($_.Exception.Message)" }
    }
    $c
}

# 1. Every PC's logs.
$start = ConvertFrom-MuIso $run.startAtUtc
$lastEnd = $start.AddSeconds($apps.Count * [int]$run.phaseSeconds + ($apps.Count - 1) * [int]$run.gapSeconds)
$deadline = $lastEnd.AddMinutes($WaitMinutes)
while ($true) {
    $missing = @()
    foreach ($app in $apps) { foreach ($v in $vms) {
        # A killed lock holder writes its last log just before it ends.
        if (-not (Test-Path -LiteralPath "$runDir\$v-$app.json")) { $missing += "$v-$app" }
    } }
    if (-not $missing.Count -or (Get-MuUtcNow) -gt $deadline) { break }
    Write-MuLine "Waiting for logs: $($missing -join ', ')" 'Yellow'
    Start-Sleep -Seconds 20
}

$drops = $null
if ($run.scenario -eq 'ShareDrop') {
    if (Test-Path -LiteralPath "$runDir\drops.json") { $drops = @((Read-MuJson "$runDir\drops.json").drops) }
    else { Add-Result 'FAIL' 'ALL' 'No drops.json: Invoke-ShareDrop.ps1 did not run, so this run proves nothing about drops.' }
}

$perf = New-Object Collections.Generic.List[string]
foreach ($app in $apps) {
    $be = "$Share\$app\$($MuApps[$app].Data)"
    $logs = @()
    foreach ($v in $vms) {
        $p = "$runDir\$v-$app.json"
        if (Test-Path -LiteralPath $p) { $logs += Read-MuJson $p } else { Add-Result 'FAIL' $app "No log from $v." }
    }
    if (-not $logs.Count) { continue }

    # Did they work at the same time?
    $firsts = @($logs | Where-Object { $_.firstOpAt } | ForEach-Object { ConvertFrom-MuIso $_.firstOpAt })
    $lasts = @($logs | Where-Object { $_.lastOpAt } | ForEach-Object { ConvertFrom-MuIso $_.lastOpAt })
    if ($firsts.Count -eq $logs.Count -and $lasts.Count -eq $logs.Count) {
        # (Measure-Object can't take dates in Windows PowerShell 5.1, so sort.)
        $overlap = (@($lasts | Sort-Object)[0] - @($firsts | Sort-Object)[-1]).TotalSeconds
        if ($run.scenario -eq 'HoldLock' -and $app -eq $apps[-1]) { $need = [int]$run.holdAfterSeconds } else { $need = [int]$run.phaseSeconds / 2 }
        if ($overlap -ge $need) { Add-Result 'PASS' $app ("{0} PCs worked at the same time for {1:N0} s" -f $logs.Count, $overlap) }
        else { Add-Result 'FAIL' $app ("The PCs only overlapped {0:N0} s (need {1} s): check the clocks and that every PC started." -f $overlap, $need) }
    } else { Add-Result 'FAIL' $app 'A PC never got to work (no first or last operation time).' }

    # Error totals.
    $sum = @{}
    foreach ($k in @('insertOk', 'atomicOk', 'atomicUncertain', 'atomicFailed', 'versionedOk', 'versionedUncertain', 'versionedFailed', 'versionedConflicts', 'versionedGaveUp', 'lockRetries', 'lockGiveUps', 'networkErrors', 'corruptErrors', 'otherErrors', 'neverReconnected', 'readsFailed')) {
        $sum[$k] = [long](($logs | ForEach-Object { [long]$_.$k } | Measure-Object -Sum).Sum)
    }
    # Every PC must really have written: a PC whose writes all failed proves nothing.
    foreach ($l in $logs) {
        $none = @()
        if ([long]$l.insertOk -eq 0) { $none += 'rows' }
        if ([long]$l.atomicOk -eq 0) { $none += 'atomic counter updates' }
        if ([long]$l.versionedOk -eq 0) { $none += 'versioned counter updates' }
        if ($none.Count) { Add-Result 'FAIL' $app "$($l.vm) saved no $($none -join ', no '): it didn't take part in the shared writing." }
    }
    if ($sum.corruptErrors) { Add-Result 'FAIL' $app "$($sum.corruptErrors) 'damaged or unrecognized database' errors (3049/3343)." }
    if ($sum.neverReconnected) { Add-Result 'FAIL' $app "A PC never got back to the share within 3 minutes ($($sum.neverReconnected) times)." }
    if ($sum.otherErrors) { Add-Result 'WARN' $app "$($sum.otherErrors) unexpected errors; see the errors lists in the logs." }
    if ($sum.atomicFailed) { Add-Result 'WARN' $app "$($sum.atomicFailed) atomic counter updates failed without a lock or network reason." }
    if ($sum.versionedFailed) { Add-Result 'WARN' $app "$($sum.versionedFailed) versioned counter updates failed without a lock or network reason." }

    $writes = $sum.insertOk + $sum.atomicOk + $sum.versionedOk + $sum.lockGiveUps
    if ($run.scenario -eq 'Basic') {
        if ($sum.networkErrors) { Add-Result 'FAIL' $app "$($sum.networkErrors) network errors during a normal run: the share dropped connections." }
        if ($writes -and $sum.lockGiveUps / $writes -gt 0.01) { Add-Result 'FAIL' $app ("Writers gave up on a lock {0} times ({1:P1} of writes): users would see 'someone else is saving' too often." -f $sum.lockGiveUps, ($sum.lockGiveUps / $writes)) }
        elseif ($sum.lockGiveUps) { Add-Result 'WARN' $app "Writers gave up on a lock $($sum.lockGiveUps) times after 5 retries." }
        else { Add-Result 'PASS' $app "No writer gave up on a lock ($($sum.lockRetries) lock retries, all recovered)." }
        if ($sum.versionedConflicts) { Add-Result 'PASS' $app "$($sum.versionedConflicts) write conflicts were caught and retried, none saved over another PC's change." }
        else { Add-Result 'WARN' $app 'No write conflicts happened, so the conflict check was not exercised.' }
    }
    if ($sum.versionedGaveUp) { Add-Result 'WARN' $app "$($sum.versionedGaveUp) versioned updates gave up after 25 conflicts in a row." }

    foreach ($l in $logs) {
        $secs = 0
        if ($l.firstOpAt -and $l.lastOpAt) { $secs = ((ConvertFrom-MuIso $l.lastOpAt) - (ConvertFrom-MuIso $l.firstOpAt)).TotalSeconds }
        $rate = 0; if ($secs -gt 0) { $rate = [int]$l.lastSeq / $secs }
        $p95 = ''; $max = ''
        if ($l.latency) { $p95 = $l.latency.p95; $max = $l.latency.max }
        $perf.Add(('{0,-5} {1,-12} rounds {2,6}  {3,5:N1}/s  p95 {4,5} ms  max {5,6} ms  conflicts {6,5}  lock retries {7,5}  gave up {8,4}  network {9,3}' -f $app, $l.vm, $l.lastSeq, $rate, $p95, $max, $l.versionedConflicts, $l.lockRetries, $l.lockGiveUps, $l.networkErrors))
    }

    # HoldLock: did the lock reach the other PCs, and did they carry on after it?
    if ($run.scenario -eq 'HoldLock') {
        $holder = @($logs | Where-Object { $_.vm -eq $run.holdVm })
        if (-not $holder.Count -or -not $holder[0].holdStart) { Add-Result 'FAIL' $app "$($run.holdVm) never took the record lock." }
        else {
            $hs = Get-MuUnixSecond (ConvertFrom-MuIso $holder[0].holdStart)
            $he = Get-MuUnixSecond (ConvertFrom-MuIso $holder[0].holdEnd)
            $how = 'released'; if ($holder[0].holderKilled) { $how = 'killed while holding it' }
            foreach ($l in @($logs | Where-Object { $_.vm -ne $run.holdVm })) {
                $locks = Get-Ticks $l $hs ($he + 1) 'lockCounter'
                if ($locks -gt 0) { Add-Result 'PASS' $app "$($l.vm) met $($run.holdVm)'s lock ($locks lock refusals while it was held)." }
                else { Add-Result 'FAIL' $app "$($l.vm) never met $($run.holdVm)'s lock: locks are not reaching across PCs." }
                # A versioned counter update, since that row is the one the holder locked.
                $during = Get-Ticks $l ($hs + 1) ($he - 1) 'okVersioned'
                if ($during -gt 0) { Add-Result 'FAIL' $app "$($l.vm) saved the locked row $during times while $($run.holdVm) held it: the lock didn't hold." }
                $ok = Get-FirstOkAfter $l ($he + 1) 'okVersioned'
                if ($ok -le $he + 15) { Add-Result 'PASS' $app "$($l.vm) carried on $($ok - $he) s after the holder $how." }
                else { Add-Result 'FAIL' $app "$($l.vm) didn't carry on within 15 s after the holder $how." }
                # One operation includes the lock retries (about 15 s at most), so over 30 s is a hang.
                if ($l.latency -and [long]$l.latency.max -gt 30000) { Add-Result 'FAIL' $app "$($l.vm) had an operation hang for $($l.latency.max) ms." }
            }
        }
    }

    # ShareDrop: did every PC notice, and get back?
    if ($run.scenario -eq 'ShareDrop' -and $null -ne $drops) {
        $d = @($drops | Where-Object { $_.app -eq $app })
        if (-not $d.Count) { Add-Result 'FAIL' $app 'The share was not dropped in this phase.' }
        else {
            $bs = Get-MuUnixSecond (ConvertFrom-MuIso $d[0].blockedAt)
            $rs = Get-MuUnixSecond (ConvertFrom-MuIso $d[0].restoredAt)
            foreach ($l in $logs) {
                $hit = (Get-Ticks $l ($bs - 2) ($rs + 60) 'net') -gt 0 -or [long]$l.maxOutageMs -gt 0
                if (-not $hit) { Add-Result 'WARN' $app "$($l.vm) saw no network error during the drop (Windows may have reconnected it unnoticed)." }
                $ok = Get-FirstOkAfter $l $rs
                if ($ok -le $rs + 90) { Add-Result 'PASS' $app "$($l.vm) was working again $($ok - $rs) s after the share came back." }
                else { Add-Result 'FAIL' $app "$($l.vm) wasn't working again within 90 s of the share coming back." }
            }
        }
    }

    # 2. The data file itself.
    $db = Open-MuDatabase $be
    try {
        $sqlRun = ConvertTo-MuSql $RunId
        $rows = @{}
        $dupes = 0; $bad = 0
        $rsr = $db.OpenRecordset("SELECT vm, seq, payload FROM zz_mu_probe WHERE run_id = $sqlRun", 4)
        while (-not $rsr.EOF) {
            $v = [string]$rsr.Fields.Item('vm').Value
            $s = [long]$rsr.Fields.Item('seq').Value
            $key = "$v|$s"
            if ($rows.ContainsKey($key)) { $dupes++ } else { $rows[$key] = $true }
            if ([string]$rsr.Fields.Item('payload').Value -ne (Get-MuPayload $v $s)) { $bad++ }
            $rsr.MoveNext()
        }
        $rsr.Close()
        if ($dupes) { Add-Result 'FAIL' $app "$dupes duplicate rows." }
        if ($bad) { Add-Result 'FAIL' $app "$bad rows came back with a damaged payload." } else { Add-Result 'PASS' $app "All $($rows.Count) rows read back intact." }

        $lost = 0; $ghost = 0; $extra = 0
        foreach ($l in $logs) {
            $failed = @{}; foreach ($s in @($l.insertFailedSeqs)) { $failed[[long]$s] = $true }
            $unsure = @{}; foreach ($s in @($l.insertUncertainSeqs)) { $unsure[[long]$s] = $true }
            for ([long]$s = 1; $s -le [long]$l.lastSeq; $s++) {
                $there = $rows.ContainsKey("$($l.vm)|$s")
                if ($unsure.ContainsKey($s)) { continue }
                if ($failed.ContainsKey($s)) { if ($there) { $ghost++ } }
                elseif (-not $there) { $lost++ }
            }
        }
        foreach ($key in $rows.Keys) {
            $parts = $key.Split('|'); $owner = @($logs | Where-Object { $_.vm -eq $parts[0] })
            if (-not $owner.Count -or [long]$parts[1] -gt [long]$owner[0].lastSeq) { $extra++ }
        }
        if ($lost) { Add-Result 'FAIL' $app "$lost rows a PC was told were saved are missing (lost writes)." }
        if ($ghost) { Add-Result 'FAIL' $app "$ghost rows a PC was told had failed were saved anyway." }
        if ($extra) { Add-Result 'FAIL' $app "$extra rows no PC says it wrote." }
        if (-not ($lost + $ghost + $extra)) { Add-Result 'PASS' $app "Every saved row is there and nothing else ($($sum.insertOk) rows)." }

        foreach ($kind in @('atomic', 'versioned')) {
            $rsc = $db.OpenRecordset("SELECT n, ver FROM zz_mu_counter WHERE run_id = $sqlRun AND kind = '$kind'", 4)
            if ($rsc.EOF) { $rsc.Close(); Add-Result 'FAIL' $app "The $kind counter row is missing."; continue }
            $n = [long]$rsc.Fields.Item('n').Value; $ver = [long]$rsc.Fields.Item('ver').Value
            $rsc.Close()
            $okN = $sum["$($kind)Ok"]; $unc = $sum["$($kind)Uncertain"]
            if ($kind -eq 'versioned' -and $n -ne $ver) { Add-Result 'FAIL' $app "Versioned counter n=$n but ver=$ver." }
            if ($n -ge $okN -and $n -le $okN + $unc) { Add-Result 'PASS' $app "$kind counter = $n, matching $okN saved updates (+$unc unsure)." }
            elseif ($n -lt $okN) { Add-Result 'FAIL' $app "$kind counter = $n but $okN updates were reported saved: $($okN - $n) lost updates." }
            else { Add-Result 'FAIL' $app "$kind counter = $n but only $okN (+$unc unsure) updates were reported saved." }
        }

        $counts = Get-TableCounts $db
        $errs = @($counts.Keys | Where-Object { [string]$counts[$_] -like 'ERROR*' })
        if ($errs.Count) { Add-Result 'FAIL' $app "Tables that no longer open: $(($errs | ForEach-Object { "$_ ($($counts[$_]))" }) -join '; ')" }
        else { Add-Result 'PASS' $app "All $($counts.Count) tables open." }
    } finally { $db.Close() }

    # 3. After everyone has closed it: lock file gone, compacted copy the same.
    $lock = [IO.Path]::ChangeExtension($be, '.laccdb')
    $until = (Get-Date).AddMinutes(3)
    while ((Test-Path -LiteralPath $lock) -and (Get-Date) -lt $until) { Start-Sleep -Seconds 5 }
    $tmpDir = Join-Path $env:TEMP "mu-$RunId-$app"
    New-Item -ItemType Directory -Force -Path $tmpDir | Out-Null
    $src = $be
    if (Test-Path -LiteralPath $lock) {
        Add-Result 'WARN' $app 'The .laccdb lock file is still there: a PC still has the file open, or a user cannot delete files on the share. Compacting a copy instead.'
        $src = Join-Path $tmpDir 'copy.accdb'
        Copy-Item -LiteralPath $be -Destination $src -Force
    } else { Add-Result 'PASS' $app 'The .laccdb lock file was removed once everyone closed the file.' }
    $packed = Join-Path $tmpDir 'compacted.accdb'
    try {
        $dbe = Open-MuEngine
        $dbe.CompactDatabase($src, $packed)
        $a = Open-MuDatabase $src -ReadOnly; $before = Get-TableCounts $a; $a.Close()
        $b = Open-MuDatabase $packed -ReadOnly; $after = Get-TableCounts $b; $b.Close()
        $diff = @($before.Keys | Where-Object { [string]$before[$_] -ne [string]$after[$_] })
        if ($diff.Count) { Add-Result 'FAIL' $app "Compacting changed row counts in: $($diff -join ', ')." }
        else { Add-Result 'PASS' $app 'A compacted copy has the same rows in every table (no hidden damage found).' }
    } catch {
        Add-Result 'FAIL' $app "Compacting the data file failed ($(Get-MuErrorCode $_): $($_.Exception.Message)): it may be damaged. Kept for inspection: $be"
    } finally {
        Close-MuEngine
        Remove-Item -LiteralPath $tmpDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

$text = @("Run $RunId ($($run.scenario)) on $($vms -join ', '): $verdict", '') + $lines + @('', 'Per PC:') + $perf
$text | Set-Content -LiteralPath "$runDir\RESULT.txt" -Encoding UTF8
Write-MuJson ([ordered]@{ runId = $RunId; scenario = $run.scenario; verdict = $verdict; results = $results; perPc = $perf }) "$runDir\RESULT.json"
Write-Host ''
$text | ForEach-Object { Write-Host $_ }
if ($verdict -eq 'FAIL') { exit 1 }
exit 0
