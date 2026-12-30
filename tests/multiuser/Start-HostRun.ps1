<#
Start-HostRun.ps1 - the one command to run on the share's PC (default
VREVIEW-01) for each test run, in 64-bit Windows PowerShell. For ShareDrop,
use an elevated (Run as administrator) window, because cutting the share off
needs admin rights.

  1. New-MuRun.ps1 sets up the run; every PC starts at the same clock time,
     -LeadMinutes from now (start Invoke-SharedWrites.ps1 on the other PCs
     before then)
  2. for ShareDrop, Invoke-ShareDrop.ps1 runs in the background
  3. this PC takes part too (Invoke-SharedWrites.ps1)
  4. Test-SharedResult.ps1 checks the data files and writes RESULT.txt

Exit code 0 is a pass (maybe with warnings), 1 a failure.
#>
param(
    [ValidateSet('Basic', 'HoldLock', 'ShareDrop')][string]$Scenario = 'Basic',
    [string]$ShareName = 'AccessData',
    [string]$LocalRoot = 'C:\MUTest',
    [string[]]$Apps = @('MG', 'SABER', 'SPM'),
    [string[]]$ExpectVms = @('VREVIEW-01', 'VREVIEW-02', 'VREVIEW-03'),
    [int]$LeadMinutes = 10,
    [int]$PhaseSeconds = 120
)
. "$PSScriptRoot\MuCommon.ps1"
Assert-Mu64Bit

$share = "\\$env:COMPUTERNAME\$ShareName"
if ($ExpectVms -notcontains $env:COMPUTERNAME) { throw "This PC ($env:COMPUTERNAME) is not in -ExpectVms. Run this on the share's PC, or pass -ExpectVms." }
if ($Scenario -eq 'HoldLock' -and $env:COMPUTERNAME -eq 'VREVIEW-02') { throw 'The lock holder (VREVIEW-02) is killed on purpose at the end, so it cannot be the PC running this.' }
if ($Scenario -eq 'ShareDrop') {
    $admin = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
    if (-not $admin) { throw 'ShareDrop needs an elevated window (Run as administrator) to cut the share off.' }
}

$runId = @(& "$PSScriptRoot\New-MuRun.ps1" -Scenario $Scenario -Share $share -Apps $Apps -ExpectVms $ExpectVms -LeadMinutes $LeadMinutes -PhaseSeconds $PhaseSeconds)[-1]
if (-not $runId) { throw 'New-MuRun.ps1 did not return a run id.' }
Write-MuLine "Start Invoke-SharedWrites.ps1 on the other PCs now, if it isn't already waiting there." 'Cyan'

$job = $null
if ($Scenario -eq 'ShareDrop') {
    # A job started from -FilePath has no $PSScriptRoot, so call the script by its full path.
    $job = Start-Job -ScriptBlock { param($dir, $name, $id) & "$dir\Invoke-ShareDrop.ps1" -ShareName $name -RunId $id } -ArgumentList $PSScriptRoot, $ShareName, $runId
}

$writesExit = 0
try {
    $global:LASTEXITCODE = 0
    & "$PSScriptRoot\Invoke-SharedWrites.ps1" -Share $share -LocalRoot $LocalRoot -Runs 1
    $writesExit = $LASTEXITCODE
} finally {
    if ($job) {
        Write-MuLine 'Waiting for the share-drop job to finish...' 'Gray'
        Wait-Job $job -Timeout 900 | Out-Null
        Receive-Job $job -ErrorAction Continue | ForEach-Object { Write-MuLine "drop: $_" 'Gray' }
        if ($job.State -ne 'Completed') { Write-MuLine "The share-drop job ended as $($job.State). Check the share is not still blocked: Get-SmbShareAccess -Name $ShareName" 'Red' }
        Remove-Job $job -Force
    }
}
if ($writesExit) { Write-MuLine "This PC's writer exited with code $writesExit." 'Yellow' }

$global:LASTEXITCODE = 0
& "$PSScriptRoot\Test-SharedResult.ps1" -Share $share -RunId $runId
exit $LASTEXITCODE
