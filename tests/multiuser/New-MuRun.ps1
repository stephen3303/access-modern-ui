<#
New-MuRun.ps1 - run on the share's PC (default VREVIEW-01) to start a test run.

Writes \\<host>\AccessData\_run\current.json, which every PC's
Invoke-SharedWrites.ps1 waits for, and adds this run's two counter rows to each
app's data file. Every PC starts at the same clock time, -LeadMinutes from now,
so there is time to start the other PCs.

The apps are tested one after another (a phase each, -PhaseSeconds long, with
-GapSeconds between), and every PC works on the same app at the same time.

Scenarios:
  Basic     every PC writes as fast as it can (leg 1)
  HoldLock  as Basic, but -HoldVm takes a record lock in each phase and holds it
            -HoldSeconds; in the last phase it is killed while holding it, like
            a PC that froze or lost power with a record open (leg 2)
  ShareDrop as Basic, while Invoke-ShareDrop.ps1 on this PC cuts every PC off
            the share for -DropSeconds in each phase (leg 2)
#>
param(
    [ValidateSet('Basic', 'HoldLock', 'ShareDrop')][string]$Scenario = 'Basic',
    [string]$Share = "\\$env:COMPUTERNAME\AccessData",
    [string[]]$Apps = @('MG', 'SABER', 'SPM'),
    [string[]]$ExpectVms = @('VREVIEW-01', 'VREVIEW-02', 'VREVIEW-03'),
    [int]$LeadMinutes = 10,
    [int]$PhaseSeconds = 120,
    [int]$GapSeconds = 60,
    [string]$HoldVm = 'VREVIEW-02',
    [int]$HoldAfterSeconds = 20,
    [int]$HoldSeconds = 30,
    [int]$DropAfterSeconds = 40,
    [int]$DropSeconds = 20
)
. "$PSScriptRoot\MuCommon.ps1"
Assert-Mu64Bit

$start = (Get-MuUtcNow).AddMinutes($LeadMinutes)
$start = $start.AddSeconds(-$start.Second).AddMilliseconds(-$start.Millisecond).AddMinutes(1)   # on a whole minute
$runId = '{0}-{1}' -f $Scenario, $start.ToString('yyyyMMdd-HHmm')

foreach ($app in $Apps) {
    $be = "$Share\$app\$($MuApps[$app].Data)"
    $db = Open-MuDatabase $be
    try {
        foreach ($kind in @('atomic', 'versioned')) {
            $db.Execute(("INSERT INTO zz_mu_counter (run_id, kind, n, ver, last_vm) VALUES ({0}, {1}, 0, 0, NULL)" -f (ConvertTo-MuSql $runId), (ConvertTo-MuSql $kind)), 128)
        }
    } finally { $db.Close() }
}
Close-MuEngine

$run = [ordered]@{
    runId = $runId; scenario = $Scenario; startAtUtc = (ConvertTo-MuIso $start)
    phaseSeconds = $PhaseSeconds; gapSeconds = $GapSeconds; apps = $Apps; expectVms = $ExpectVms
    holdVm = $HoldVm; holdAfterSeconds = $HoldAfterSeconds; holdSeconds = $HoldSeconds
    dropAfterSeconds = $DropAfterSeconds; dropSeconds = $DropSeconds
    createdBy = $env:COMPUTERNAME; createdAt = (ConvertTo-MuIso (Get-MuUtcNow))
}
New-Item -ItemType Directory -Force -Path "$Share\_run\$runId" | Out-Null
Write-MuJson $run "$Share\_run\$runId\run.json"
Write-MuJson $run "$Share\_run\current.json"
$total = $Apps.Count * $PhaseSeconds + ($Apps.Count - 1) * $GapSeconds
Write-MuLine ("Run {0} starts at {1:HH:mm} UTC ({2:HH:mm} on this PC) and takes about {3} minutes." -f $runId, $start, $start.ToLocalTime(), [Math]::Ceiling($total / 60)) 'Green'
$runId
