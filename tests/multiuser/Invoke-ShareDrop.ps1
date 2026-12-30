<#
Invoke-ShareDrop.ps1 - run on the share's PC during a ShareDrop run, in an
elevated (Run as administrator) 64-bit Windows PowerShell. Start-HostRun.ps1
starts it for you in the background.

In each app's phase, -DropAfterSeconds in, it cuts every PC off the share for
-DropSeconds, the way a network blip or a server restart would:
  1. denies the share to the test account (Block-SmbShareAccess), so nobody
     can reconnect, and
  2. closes every open file on the share (Close-SmbOpenFile) and every SMB
     session to this PC (Close-SmbSession), so every PC's open data file is
     cut mid-work;
then lifts the block. Writes the drop times to \\<host>\AccessData\_run\<run>\drops.json.

The data files are test copies; if one is damaged, that is the finding, and
the _pristine copies are there to start over.
#>
param(
    [string]$ShareName = 'AccessData',
    [string]$RunId = ''
)
. "$PSScriptRoot\MuCommon.ps1"

$share = Get-SmbShare -Name $ShareName
$localRun = Join-Path $share.Path '_run'
if (-not $RunId) { $RunId = (Read-MuJson (Join-Path $localRun 'current.json')).runId }
$run = Read-MuJson (Join-Path $localRun "$RunId\run.json")
if ($run.scenario -ne 'ShareDrop') { throw "Run $RunId is a $($run.scenario) run, not ShareDrop." }
$info = Read-MuJson (Join-Path $localRun 'share.json')
$account = [string]$info.grantTo

$start = ConvertFrom-MuIso $run.startAtUtc
$drops = @()
$apps = @($run.apps)
try {
    for ($i = 0; $i -lt $apps.Count; $i++) {
        $at = $start.AddSeconds($i * ([int]$run.phaseSeconds + [int]$run.gapSeconds) + [int]$run.dropAfterSeconds)
        while ((Get-MuUtcNow) -lt $at) { Start-Sleep -Milliseconds 200 }
        $d = [ordered]@{ app = [string]$apps[$i]; blockedAt = (ConvertTo-MuIso (Get-MuUtcNow)); filesClosed = 0; restoredAt = '' }
        Block-SmbShareAccess -Name $ShareName -AccountName $account -Force | Out-Null
        $open = @(Get-SmbOpenFile | Where-Object { $_.ShareRelativePath -and $_.Path -like "$($share.Path)\*" })
        $d.filesClosed = $open.Count
        if ($open.Count) { $open | Close-SmbOpenFile -Force -ErrorAction SilentlyContinue }
        # Share rights are only checked when a PC connects, so also end every
        # PC's SMB session to this PC; their reconnects then meet the block.
        $sessions = @(Get-SmbSession -ErrorAction SilentlyContinue)
        if ($sessions.Count) { $sessions | Close-SmbSession -Force -ErrorAction SilentlyContinue }
        Write-MuLine "$($apps[$i]): share cut off ($($open.Count) open files closed) for $($run.dropSeconds) s" 'Yellow'
        Start-Sleep -Seconds ([int]$run.dropSeconds)
        Unblock-SmbShareAccess -Name $ShareName -AccountName $account -Force | Out-Null
        $d.restoredAt = ConvertTo-MuIso (Get-MuUtcNow)
        Write-MuLine "$($apps[$i]): share back" 'Green'
        $drops += $d
    }
} finally {
    # Never leave the share blocked.
    try { Unblock-SmbShareAccess -Name $ShareName -AccountName $account -Force | Out-Null } catch { }
    Write-MuJson ([ordered]@{ runId = $RunId; drops = $drops }) (Join-Path $localRun "$RunId\drops.json")
}
