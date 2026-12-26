# Runs tools\Test-MovedBackend.ps1 against a small app made here from the kit, twice:
# an app with its own MeasureText (beside the whole kit folder, adapter included, as the
# README sets one up) and an app that relies on kit\adapters. Both must pass, each with
# the right MeasureText. native-smoke.ps1 calls this; needs Microsoft Access.
param([Parameter(Mandatory = $true)][string]$OutputDirectory)
$ErrorActionPreference = 'Stop'
$repo = Split-Path -Parent $PSScriptRoot
$app = Join-Path $OutputDirectory 'moved-tool-app'
$src = Join-Path $app 'src\modules'
New-Item -ItemType Directory -Force $src, (Join-Path $app 'kit'), (Join-Path $app 'tools'), (Join-Path $app 'tests') | Out-Null
Copy-Item (Join-Path $repo 'kit\modules') (Join-Path $app 'kit\modules') -Recurse
Copy-Item (Join-Path $repo 'kit\adapters') (Join-Path $app 'kit\adapters') -Recurse
Copy-Item (Join-Path $repo 'tools\AccessWatch.ps1') (Join-Path $app 'tools')
Copy-Item (Join-Path $repo 'examples\palette\*.bas') $src
Copy-Item (Join-Path $repo 'examples\modules\modErrors.bas') $src
Copy-Item (Join-Path $PSScriptRoot 'modTestHooks.bas') $src

# The app's own test. The stand-in MeasureText (modTestHooks) counts characters, so
# it gives "WWW" and "iii" one width; the adapter measures the font.
@'
Option Compare Database
Option Explicit
Public Function TestMovedBackend(ByVal dataFile As String, ByVal workFolder As String) As String
    Dim moved As String, tries As Long, t As Single, moveErr As Long
    On Error GoTo Failed
    g_Silent = True
    moved = workFolder & "\moved.accdb"
    KitLinkTables dataFile, Array("mv_items")
    For tries = 1 To 10
        On Error Resume Next
        Err.Clear
        Name dataFile As moved
        moveErr = Err.Number
        On Error GoTo Failed
        If moveErr = 0 Then Exit For
        t = Timer: Do While Timer - t < 0.2 And Timer >= t: DoEvents: Loop
    Next
    If moveErr <> 0 Then Err.Raise 5, , "the data file couldn't be moved (error " & moveErr & ")"
    KitSetBackendTestPicks Array(moved)
    If Not KitEnsureBackend("mv_items", "tool_be.accdb") Then Err.Raise 5, , "the moved file wasn't accepted"
    If KitBackendPath("mv_items") <> moved Then Err.Raise 5, , "the table wasn't relinked"
    KitSetBackendTestPicks Empty
    TestMovedBackend = "PASS " & IIf(MeasureText("WWW", 9, 400) = MeasureText("iii", 9, 400), "own", "adapter")
    Exit Function
Failed:
    TestMovedBackend = "FAIL: " & Err.Description
End Function
'@ | Set-Content (Join-Path $app 'tests\modMovedBackendTest.bas') -Encoding ASCII

# Its data file.
$backEnd = Join-Path $app 'tool_be.accdb'
. (Join-Path $repo 'tools\AccessWatch.ps1')
$access = New-Object -ComObject Access.Application
$watch = Start-AccessWatch $access -TimeoutSec 120
try {
    $access.NewCurrentDatabase($backEnd)
    $access.DoCmd.RunSQL('CREATE TABLE mv_items (id LONG PRIMARY KEY)')
}
finally { $dialogs = @(Stop-AccessWatch $watch $access) }
if ($dialogs.Count) { throw ('Access showed a dialog: ' + ($dialogs -join ' / ')) }

foreach ($hook in 'own', 'adapter') {
    if ($hook -eq 'adapter') {
        $hooks = Join-Path $src 'modTestHooks.bas'
        $text = [IO.File]::ReadAllText($hooks) -replace "`r?`n", "`r`n"
        $text = [regex]::Replace($text, '(?s)Public Function MeasureText\(.*?End Function\r\n', '')
        [IO.File]::WriteAllText($hooks, $text, [Text.Encoding]::ASCII)
    }
    $ErrorActionPreference = 'Continue'     # anything on its error output is the exit code's to judge
    $out = @(& powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $repo 'tools\Test-MovedBackend.ps1') -AppRoot $app -BackEnd $backEnd)
    $code = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    $out | ForEach-Object { Write-Output "Test-MovedBackend ($hook MeasureText): $_" }
    if ($code -ne 0 -or $out -notcontains "PASS $hook") { throw "Test-MovedBackend.ps1 failed for an app with the $hook MeasureText (exit $code): $($out -join ' / ')" }
}
