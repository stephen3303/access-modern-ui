<#
Invoke-SharedWrites.ps1 - run on EVERY PC in the test (the share's own PC too),
after Install-TestCopy.ps1, in 64-bit Windows PowerShell.

Waits for the next run New-MuRun.ps1 sets up, then, at the same clock time as
the other PCs, works each app's data file through this PC's own front end copy
(C:\MUTest\<App>), as a busy user would, for the run's phase length:

  insert    a new zz_mu_probe row (this PC, a sequence number, a payload the
            result check can rebuild, so a damaged row shows up)
  atomic    UPDATE ... SET n = n + 1 on the run's shared counter (one statement)
  versioned read the second counter's version, then UPDATE ... WHERE ver = <read>:
            the "has someone saved since I read it?" check the apps use; a
            refusal is a write conflict, counted, and the update is tried again
  read      every 10th round: count the run's rows and read one of the app's
            own tables

Lock errors are retried the kit's way (5 retries, waits doubling from 120 ms).
A network error closes the copy and reopens it until the share answers again.
After each app it writes its counts and timings to
\\<host>\AccessData\_run\<run>\<PC>-<App>.json (and C:\MUTest\logs).

  -Runs  how many runs to take part in before stopping (default 1).
#>
param(
    [string]$Share = '\\VREVIEW-01\AccessData',
    [string]$LocalRoot = 'C:\MUTest',
    [int]$Runs = 1,
    [int]$WaitMinutes = 45
)
. "$PSScriptRoot\MuCommon.ps1"
Assert-Mu64Bit

$vm = $env:COMPUTERNAME
$doneFile = Join-Path $LocalRoot 'done-runs.txt'
if (-not (Test-Path -LiteralPath $LocalRoot)) { throw "$LocalRoot not found. Run Install-TestCopy.ps1 first." }

function Get-NextRun {
    $done = @()
    if (Test-Path -LiteralPath $doneFile) { $done = @(Get-Content -LiteralPath $doneFile) }
    $deadline = (Get-Date).AddMinutes($WaitMinutes)
    while ((Get-Date) -lt $deadline) {
        $cur = "$Share\_run\current.json"
        if (Test-Path -LiteralPath $cur) {
            try { $run = Read-MuJson $cur } catch { $run = $null }
            if ($run -and $done -notcontains $run.runId) {
                $start = ConvertFrom-MuIso $run.startAtUtc
                if ((Get-MuUtcNow) -lt $start.AddSeconds([int]$run.phaseSeconds / 2)) { return $run }
                Write-MuLine "Run $($run.runId) started at $($start.ToLocalTime().ToString('HH:mm')) and is too far along to join. Waiting for the next one." 'Yellow'
                $done += $run.runId
            }
        }
        Start-Sleep -Seconds 10
    }
    throw "No new run in $WaitMinutes minutes. Start one on the host with New-MuRun.ps1 (or Start-HostRun.ps1)."
}

function Wait-Until([datetime]$utc, [string]$what) {
    $first = $true
    while ((Get-MuUtcNow) -lt $utc) {
        if ($first) { Write-MuLine "Waiting for $what at $($utc.ToLocalTime().ToString('HH:mm:ss'))" ; $first = $false }
        $left = ($utc - (Get-MuUtcNow)).TotalMilliseconds
        Start-Sleep -Milliseconds ([Math]::Max(50, [Math]::Min(1000, $left)))
    }
}

function Connect-Fe([string]$fe) {
    if ($script:Mu.Db) { try { $script:Mu.Db.Close() } catch { } ; $script:Mu.Db = $null }
    $db = Open-MuDatabase $fe
    try { [void](Get-MuScalar $db 'SELECT Count(*) FROM zz_mu_counter') }   # touches the share
    catch { try { $db.Close() } catch { } ; throw }
    $script:Mu.Db = $db
    $db
}

# Reopens the copy until the share answers (up to 3 minutes). Returns ms taken or -1.
function Restore-Fe([string]$fe, $log) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    while ($sw.Elapsed.TotalSeconds -lt 180) {
        try {
            [void](Connect-Fe $fe)
            $log.reconnects++
            $ms = $sw.ElapsedMilliseconds
            if ($ms -gt $log.maxOutageMs) { $log.maxOutageMs = $ms }
            return $ms
        } catch { Start-Sleep -Seconds 2 }
    }
    $log.neverReconnected++
    -1
}

function Add-Event($log, [string]$op, $r) {
    if ($log.errors.Count -lt 40) {
        $log.errors += [ordered]@{ at = (ConvertTo-MuIso (Get-MuUtcNow)); op = $op; kind = $r.Kind; code = $r.Code; message = $r.Message }
    }
}

function Add-Tick($log, [string]$field) {
    $sec = [string](Get-MuUnixSecond (Get-MuUtcNow))
    # ok: any write saved; okVersioned: a versioned counter update saved (the row
    # HoldLock locks); lock: any lock refusal; lockCounter: a lock refusal on a
    # counter update; net: a network error.
    if (-not $log.timeline.ContainsKey($sec)) { $log.timeline[$sec] = @{ ok = 0; okVersioned = 0; lock = 0; lockCounter = 0; net = 0 } }
    $log.timeline[$sec][$field]++
}

# Records a failed op's kind; reconnects on a network error. Returns $true when
# the connection had dropped, so the caller can't tell whether the write landed.
function Register-Failure($log, [string]$op, $r, [string]$fe, [switch]$Counter) {
    Add-Event $log $op $r
    switch ($r.Kind) {
        'lock'    { $log.lockGiveUps++; Add-Tick $log 'lock'; if ($Counter) { Add-Tick $log 'lockCounter' }; return $false }
        'network' { $log.networkErrors++; Add-Tick $log 'net'; [void](Restore-Fe $fe $log); return $true }
        'corrupt' { $log.corruptErrors++; [void](Restore-Fe $fe $log); return $true }
        default {
            $log.otherErrors++
            # An error we don't know: if the share stopped answering, reconnect.
            try { [void](Get-MuScalar $script:Mu.Db 'SELECT Count(*) FROM zz_mu_counter'); return $false }
            catch { [void](Restore-Fe $fe $log); return $true }
        }
    }
}

# Counts lock refusals that a retry got past, so HoldLock can see the lock was met.
function Add-Retries($log, $r, [switch]$Counter) {
    $log.lockRetries += $r.Retries
    if ($r.Retries) { Add-Tick $log 'lock'; if ($Counter) { Add-Tick $log 'lockCounter' } }
}

function Save-Log($log, [string]$runId, [string]$app) {
    $log.endedAt = ConvertTo-MuIso (Get-MuUtcNow)
    $ms = @($log.opMs | Sort-Object)
    if ($ms.Count) {
        $log.latency = [ordered]@{ ops = $ms.Count; p50 = $ms[[int][Math]::Floor($ms.Count * 0.5)]; p95 = $ms[[int][Math]::Min($ms.Count - 1, [Math]::Floor($ms.Count * 0.95))]; max = $ms[-1] }
    }
    $out = [ordered]@{}
    foreach ($k in $log.Keys) { if ($k -ne 'opMs') { $out[$k] = $log[$k] } }
    $name = "$vm-$app.json"
    Write-MuJson $out (Join-Path $LocalRoot "logs\$runId\$name")
    $deadline = (Get-Date).AddMinutes(3)
    while ($true) {
        try { Write-MuJson $out "$Share\_run\$runId\$name"; break }
        catch {
            if ((Get-Date) -gt $deadline) { Write-MuLine "Couldn't write the log to the share; it is in $LocalRoot\logs\$runId" 'Red'; break }
            Start-Sleep -Seconds 5
        }
    }
}

function Invoke-Phase($run, [string]$app, [datetime]$phaseStart, [bool]$lastPhase) {
    $runId = [string]$run.runId
    $phaseEnd = $phaseStart.AddSeconds([int]$run.phaseSeconds)
    $fe = @(Get-ChildItem -LiteralPath (Join-Path $LocalRoot $app) -Filter *.accde)
    if ($fe.Count -ne 1) { throw "No front end copy in $LocalRoot\$app. Run Install-TestCopy.ps1." }
    $fe = $fe[0].FullName
    $isHolder = ($run.scenario -eq 'HoldLock' -and $run.holdVm -eq $vm)
    $holdAt = $phaseStart.AddSeconds([int]$run.holdAfterSeconds)

    $log = [ordered]@{
        runId = $runId; scenario = [string]$run.scenario; vm = $vm; app = $app; frontEnd = $fe
        phaseStart = (ConvertTo-MuIso $phaseStart); phaseEnd = (ConvertTo-MuIso $phaseEnd)
        firstOpAt = ''; lastOpAt = ''; endedAt = ''
        lastSeq = 0; insertOk = 0; insertFailedSeqs = @(); insertUncertainSeqs = @()
        atomicOk = 0; atomicFailed = 0; atomicUncertain = 0
        versionedOk = 0; versionedConflicts = 0; versionedGaveUp = 0; versionedFailed = 0; versionedUncertain = 0
        readsOk = 0; readsFailed = 0
        lockRetries = 0; lockGiveUps = 0; networkErrors = 0; corruptErrors = 0; otherErrors = 0
        reconnects = 0; maxOutageMs = 0; neverReconnected = 0
        holder = $isHolder; holdStart = ''; holdEnd = ''; holderKilled = $false
        appTables = @(); errors = @(); timeline = @{}; latency = $null; opMs = New-Object Collections.Generic.List[long]
    }

    Wait-Until $phaseStart "$app ($runId)"
    $db = $null
    try { $db = Connect-Fe $fe } catch { if ((Restore-Fe $fe $log) -lt 0) { throw "${app}: can't open $fe against the share" } }

    # The app's own linked tables, read in turn by the read step.
    foreach ($td in @($script:Mu.Db.TableDefs)) {
        $p = Get-MuConnectPath ([string]$td.Connect)
        if ($p -and $p.StartsWith($Share, [StringComparison]::OrdinalIgnoreCase) -and ([string]$td.Name) -notlike 'zz_mu_*') { $log.appTables += [string]$td.Name }
    }
    $sqlRun = ConvertTo-MuSql $runId
    $sqlVm = ConvertTo-MuSql $vm
    $seq = 0
    $held = $false

    Write-MuLine "${app}: writing until $($phaseEnd.ToLocalTime().ToString('HH:mm:ss'))" 'Cyan'
    while ((Get-MuUtcNow) -lt $phaseEnd) {
        if ($log.firstOpAt -eq '') { $log.firstOpAt = ConvertTo-MuIso (Get-MuUtcNow) }

        # HoldLock: this PC takes a record lock on the versioned counter and keeps it.
        if ($isHolder -and -not $held -and (Get-MuUtcNow) -ge $holdAt) {
            $held = $true
            $rs = $null
            $got = $false
            $tryUntil = (Get-Date).AddSeconds(15)
            while (-not $got -and (Get-Date) -lt $tryUntil) {
                try {
                    $rs = $script:Mu.Db.OpenRecordset("SELECT n, ver FROM zz_mu_counter WHERE run_id = $sqlRun AND kind = 'versioned'", 2, 0, 2)  # dynaset, pessimistic
                    $rs.Edit()
                    $got = $true
                } catch { if ($rs) { try { $rs.Close() } catch { } ; $rs = $null } ; Start-Sleep -Milliseconds 200 }
            }
            if (-not $got) { Add-Event $log 'hold' @{ Kind = 'lock'; Code = 0; Message = 'Could not take the record lock in 15 s' } }
            else {
                $log.holdStart = ConvertTo-MuIso (Get-MuUtcNow)
                Write-MuLine "${app}: holding a record lock for $($run.holdSeconds) s" 'Yellow'
                Start-Sleep -Seconds ([int]$run.holdSeconds)
                $log.holdEnd = ConvertTo-MuIso (Get-MuUtcNow)
                if ($lastPhase) {
                    # Like a PC that froze or lost power with the record open: no release, just gone.
                    $log.holderKilled = $true
                    $log.lastOpAt = $log.holdEnd
                    $log.lastSeq = $seq
                    Save-Log $log $runId $app
                    Write-MuLine "${app}: ending this PowerShell (and its Access engine) while holding the lock, on purpose. Exit code 3 is expected." 'Yellow'
                    Add-Content -LiteralPath $doneFile -Value $runId
                    if ($script:Mu.AccessPid) { Stop-Process -Id $script:Mu.AccessPid -Force -ErrorAction SilentlyContinue }
                    [Environment]::Exit(3)
                }
                try { $rs.CancelUpdate() } catch { }
                try { $rs.Close() } catch { }
            }
            continue
        }

        $seq++
        $log.lastSeq = $seq
        $db = $script:Mu.Db

        # insert
        $payload = ConvertTo-MuSql (Get-MuPayload $vm $seq)
        $sql = "INSERT INTO zz_mu_probe (run_id, vm, seq, wrote_at, payload) VALUES ($sqlRun, $sqlVm, $seq, Now(), $payload)"
        $r = Invoke-MuWithLockRetry { $script:Mu.Db.Execute($sql, 128) }
        Add-Retries $log $r; $log.opMs.Add($r.Ms)
        if ($r.Ok) { $log.insertOk++; Add-Tick $log 'ok' }
        else {
            [void](Register-Failure $log 'insert' $r $fe)
            $saved = $null
            if ($r.Kind -ne 'lock') {
                # Did it land anyway (say, before the share went away)? Ask, now we're back.
                try { $saved = [int](Get-MuScalar $script:Mu.Db "SELECT Count(*) FROM zz_mu_probe WHERE run_id = $sqlRun AND vm = $sqlVm AND seq = $seq") } catch { $saved = $null }
            }
            if ($saved -eq 1) { $log.insertOk++ }
            elseif ($saved -eq 0 -or $r.Kind -eq 'lock') { $log.insertFailedSeqs += $seq }
            else { $log.insertUncertainSeqs += $seq }
        }

        # atomic counter
        $sql = "UPDATE zz_mu_counter SET n = n + 1, last_vm = $sqlVm WHERE run_id = $sqlRun AND kind = 'atomic'"
        $r = Invoke-MuWithLockRetry { $script:Mu.Db.Execute($sql, 128); [int]$script:Mu.Db.RecordsAffected }
        Add-Retries $log $r -Counter; $log.opMs.Add($r.Ms)
        if ($r.Ok -and $r.Value -eq 1) { $log.atomicOk++; Add-Tick $log 'ok' }
        elseif ($r.Ok) { $log.atomicFailed++; Add-Event $log 'atomic' @{ Kind = 'other'; Code = 0; Message = "updated $($r.Value) rows, expected 1" } }
        else {
            $dropped = Register-Failure $log 'atomic' $r $fe -Counter
            if ($dropped) { $log.atomicUncertain++ }
            elseif ($r.Kind -eq 'other') { $log.atomicFailed++ }   # lock give-ups are counted in lockGiveUps
        }

        # versioned counter: read the version, write only if nobody saved since
        $done = $false
        for ($try = 0; $try -lt 25 -and -not $done; $try++) {
            if ($try -gt 0) { try { $script:Mu.Engine.Idle(8) } catch { } }   # dbRefreshCache: read what others saved
            $r = Invoke-MuWithLockRetry {
                $v = [int](Get-MuScalar $script:Mu.Db "SELECT ver FROM zz_mu_counter WHERE run_id = $sqlRun AND kind = 'versioned'")
                $script:Mu.Db.Execute("UPDATE zz_mu_counter SET n = n + 1, ver = ver + 1, last_vm = $sqlVm WHERE run_id = $sqlRun AND kind = 'versioned' AND ver = $v", 128)
                [int]$script:Mu.Db.RecordsAffected
            }
            Add-Retries $log $r -Counter; $log.opMs.Add($r.Ms)
            if ($r.Ok -and $r.Value -eq 1) { $log.versionedOk++; Add-Tick $log 'ok'; Add-Tick $log 'okVersioned'; $done = $true }
            elseif ($r.Ok) { $log.versionedConflicts++ }
            else {
                $dropped = Register-Failure $log 'versioned' $r $fe -Counter
                if ($dropped) { $log.versionedUncertain++ }
                elseif ($r.Kind -eq 'other') { $log.versionedFailed++ }   # lock give-ups are counted in lockGiveUps
                $done = $true
            }
        }
        if (-not $done) { $log.versionedGaveUp++ }

        # read, every 10th round
        if ($seq % 10 -eq 0) {
            $tbl = ''
            if ($log.appTables.Count) { $tbl = $log.appTables[($seq / 10) % $log.appTables.Count] }
            $r = Invoke-MuWithLockRetry {
                [void](Get-MuScalar $script:Mu.Db "SELECT Count(*) FROM zz_mu_probe WHERE run_id = $sqlRun")
                if ($tbl) { $rs = $script:Mu.Db.OpenRecordset("SELECT TOP 1 * FROM [$tbl]", 4); $rs.Close() }
            }
            Add-Retries $log $r
            if ($r.Ok) { $log.readsOk++ } else { $log.readsFailed++; [void](Register-Failure $log "read $tbl" $r $fe) }
        }
        $log.lastOpAt = ConvertTo-MuIso (Get-MuUtcNow)
    }

    Close-MuEngine
    Save-Log $log $runId $app
    $line = "${app}: $seq rounds, inserts $($log.insertOk), conflicts $($log.versionedConflicts), lock retries $($log.lockRetries), gave up $($log.lockGiveUps), network errors $($log.networkErrors)"
    if ($log.corruptErrors) { Write-MuLine "$line, DAMAGED-FILE ERRORS $($log.corruptErrors)" 'Red' } else { Write-MuLine $line 'Green' }
}

for ($n = 1; $n -le $Runs; $n++) {
    $run = Get-NextRun
    Write-MuLine "Joined run $($run.runId) ($($run.scenario)), starting $((ConvertFrom-MuIso $run.startAtUtc).ToLocalTime().ToString('HH:mm'))" 'Green'
    $start = ConvertFrom-MuIso $run.startAtUtc
    $apps = @($run.apps)
    for ($i = 0; $i -lt $apps.Count; $i++) {
        $phaseStart = $start.AddSeconds($i * ([int]$run.phaseSeconds + [int]$run.gapSeconds))
        Invoke-Phase $run ([string]$apps[$i]) $phaseStart ($i -eq $apps.Count - 1)
    }
    Add-Content -LiteralPath $doneFile -Value $run.runId
    Write-MuLine "Run $($run.runId) done on $vm." 'Green'
}
exit 0
