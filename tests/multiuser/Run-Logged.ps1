<#
Run-Logged.ps1 - runs one of the test steps in its own window with a log, so a
Claude session (whose commands time out after a few minutes) can start it and
check on it. Writes every line to C:\MUTest\<Name>.log as it happens, and the
exit code to C:\MUTest\<Name>.exit when it ends, even if the step throws.

  -Step      Start-HostRun or Invoke-SharedWrites
  -Name      log name, e.g. host-Basic or writes-1
  -Scenario  for Start-HostRun: Basic, HoldLock or ShareDrop

Start it like this, and keep the process id it prints:
  (Start-Process powershell.exe -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File','C:\MUTest-src\kit\tests\multiuser\Run-Logged.ps1','-Step','Start-HostRun','-Name','host-Basic','-Scenario','Basic').Id
The step is over when the .exit file appears or that process is gone.
#>
param(
    [Parameter(Mandatory = $true)][ValidateSet('Start-HostRun', 'Invoke-SharedWrites')][string]$Step,
    [Parameter(Mandatory = $true)][string]$Name,
    [string]$Scenario = 'Basic',
    [string]$LogDir = 'C:\MUTest'
)
if (-not (Test-Path -LiteralPath $LogDir)) { New-Item -ItemType Directory -Force -Path $LogDir | Out-Null }
$log = Join-Path $LogDir "$Name.log"
$exitFile = Join-Path $LogDir "$Name.exit"
Remove-Item -LiteralPath $exitFile -ErrorAction SilentlyContinue
Set-Content -LiteralPath $log -Value "[$(Get-Date -Format s)] $Step $Scenario started" -Encoding UTF8
$code = 99
try {
    $global:LASTEXITCODE = 0
    $script = Join-Path $PSScriptRoot "$Step.ps1"
    # Add-Content per line, so every line is on disk even if the step ends the process.
    if ($Step -eq 'Start-HostRun') {
        & $script -Scenario $Scenario *>&1 | ForEach-Object { $t = "$_"; Write-Host $t; Add-Content -LiteralPath $log -Value $t -Encoding UTF8 }
    } else {
        & $script *>&1 | ForEach-Object { $t = "$_"; Write-Host $t; Add-Content -LiteralPath $log -Value $t -Encoding UTF8 }
    }
    $code = [int]$LASTEXITCODE
} catch {
    Add-Content -LiteralPath $log -Value "ERROR: $($_.Exception.Message)" -Encoding UTF8
    Add-Content -LiteralPath $log -Value ($_.ScriptStackTrace) -Encoding UTF8
    $code = 1
} finally {
    Add-Content -LiteralPath $log -Value "[$(Get-Date -Format s)] ended with exit code $code" -Encoding UTF8
    Set-Content -LiteralPath $exitFile -Value $code -Encoding ASCII
}
exit $code
