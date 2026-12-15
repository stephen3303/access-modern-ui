# Prompts for the three-PC shared data file test

Paste one prompt into a Claude session on each VM. Each runs PowerShell on that
VM only. The scripts are on branch `claude/project-thread-3g2ckh` of
access-modern-ui (folder `tests/multiuser`) until it merges into main.

Before you start:

* **VREVIEW-01's session must be started as administrator** (Run as
  administrator), because making the share and the share-drop run need it.
  A session can't raise itself past the Windows admin prompt.
* Each VM needs git signed in to GitHub (both repos are private), as for the
  earlier regression runs.

Order: paste VREVIEW-01's first (it makes the share). VREVIEW-02 and 03 can be
pasted at the same time or any time within about 10 minutes after; they wait
for the share and then for the run.

The runs take 20 to 35 minutes, longer than a session's command time limit, so
each prompt starts them in their own window through `Run-Logged.ps1`, which
writes a log and an exit-code file, and has the session check on them.

---

## [VM work] VREVIEW-01, leg 1 (share host)

```text
This is VREVIEW-01, the host for a three-PC shared Access data file test. Work only on this PC. Run every PowerShell step with 64-bit Windows PowerShell 5.1: C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe. Don't push to any repo, don't change the scripts, and don't change anything outside the steps below. If a step fails, stop and report the error.

This session must be running as administrator. Check first: powershell -NoProfile -Command "([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')". If that prints False, stop and tell me.

1. Get the scripts and the releases (if a folder already exists, run git -C <folder> pull instead of cloning):
   git clone -b claude/project-thread-3g2ckh https://github.com/stephen3303/access-modern-ui C:\MUTest-src\kit
   git clone --filter=blob:none --sparse -b main https://github.com/stephen3303/navy-access-programs C:\MUTest-src\releases
   git -C C:\MUTest-src\releases sparse-checkout set Message-Generator/v1.3.0 SABER/v1.6.0 Submarine-Program-Manager/v1.5.0
2. Make the share. This creates the file share \\VREVIEW-01\AccessData on C:\AccessData, gives Everyone change rights there, and turns on Windows Firewall's File and Printer Sharing rules:
   powershell -NoProfile -ExecutionPolicy Bypass -File C:\MUTest-src\kit\tests\multiuser\Setup-Share.ps1 -ReleaseRoot C:\MUTest-src\releases -OpenFirewall
   If it says test data files already exist from an earlier run, run it again with -Force added.
3. Install this PC's test copies:
   powershell -NoProfile -ExecutionPolicy Bypass -File C:\MUTest-src\kit\tests\multiuser\Install-TestCopy.ps1
4. Start the run in its own window, with a log, because it takes about 25 minutes (10 to let the other PCs join, 8 for the run, then the check):
   (Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File','C:\MUTest-src\kit\tests\multiuser\Run-Logged.ps1','-Step','Start-HostRun','-Name','host-Basic','-Scenario','Basic').Id
   Keep the process id it prints. Check C:\MUTest\host-Basic.log every few minutes; the step is over when C:\MUTest\host-Basic.exit appears or that process is gone.
5. Report back: the exit code of each step, any PROBLEM, FAIL or WARN lines, and the whole of \\VREVIEW-01\AccessData\_run\<run>\RESULT.txt (the log names the run).
```

## [VM work] VREVIEW-02 and VREVIEW-03, leg 1

Paste the same prompt on each.

```text
This PC takes part in a three-PC shared Access data file test with VREVIEW-01 as the share host. Work only on this PC. Run every PowerShell step with 64-bit Windows PowerShell 5.1: C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe. No administrator rights are needed. Don't push to any repo, don't change the scripts, and don't change anything outside the steps below. If a step fails, stop and report the error.

1. Get the scripts (if C:\MUTest-src\kit already exists, run git -C C:\MUTest-src\kit pull instead):
   git clone -b claude/project-thread-3g2ckh https://github.com/stephen3303/access-modern-ui C:\MUTest-src\kit
2. Install this PC's test copies. It waits up to 30 minutes for VREVIEW-01 to finish making the share:
   powershell -NoProfile -ExecutionPolicy Bypass -File C:\MUTest-src\kit\tests\multiuser\Install-TestCopy.ps1
   If it says access to \\VREVIEW-01\AccessData is denied, stop and tell me: I'll sign in to the share myself. Don't ask me for or type any password.
   If it says this PC's clock is more than 5 s off, stop and tell me; don't change the clock.
3. Take part in the run, in its own window with a log, because it waits for VREVIEW-01 to start the run and then works for about 8 minutes:
   (Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File','C:\MUTest-src\kit\tests\multiuser\Run-Logged.ps1','-Step','Invoke-SharedWrites','-Name','writes-1').Id
   Keep the process id it prints. Check C:\MUTest\writes-1.log every few minutes; the step is over when C:\MUTest\writes-1.exit appears or that process is gone.
4. Report back: the exit code of each step, every PROBLEM line, and the last lines of the log (one line per app).
```

---

## Leg 2 (after leg 1 passes)

Two more runs, one after the other: HoldLock, then ShareDrop. For each run,
start VREVIEW-02 and 03 first, then VREVIEW-01.

### [VM work] VREVIEW-02 and VREVIEW-03, leg 2

```text
Same three-PC shared data file test, leg 2, on this PC. Same rules as before: 64-bit Windows PowerShell 5.1, don't change the scripts, don't push anything, stop and report on any error.
1. git -C C:\MUTest-src\kit pull
2. Start the writer for the first run (HoldLock) in its own window:
   (Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File','C:\MUTest-src\kit\tests\multiuser\Run-Logged.ps1','-Step','Invoke-SharedWrites','-Name','writes-hold').Id
   Keep the process id it prints, and check C:\MUTest\writes-hold.log every few minutes; the step is over when C:\MUTest\writes-hold.exit appears or that process is gone. On VREVIEW-02 this run ends on purpose by ending its own PowerShell while holding a record lock, like a PC that froze: the log says "Exit code 3 is expected" and no .exit file appears. That's the expected result.
3. Then start it again for the second run (ShareDrop), the same way with -Name writes-drop, and wait for it to finish the same way.
4. Report back each run's exit code and the last lines of each log.
```

### [VM work] VREVIEW-01, leg 2

```text
Same three-PC shared data file test, leg 2, on the host VREVIEW-01. This session must be running as administrator. Same rules as before: 64-bit Windows PowerShell 5.1, don't change the scripts, don't push anything, stop and report on any error.
1. git -C C:\MUTest-src\kit pull
2. Hold-lock run (about 25 minutes), in its own window:
   (Start-Process -FilePath C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -PassThru -ArgumentList '-NoProfile','-ExecutionPolicy','Bypass','-File','C:\MUTest-src\kit\tests\multiuser\Run-Logged.ps1','-Step','Start-HostRun','-Name','host-HoldLock','-Scenario','HoldLock').Id
   Keep the process id it prints, and check C:\MUTest\host-HoldLock.log every few minutes; the step is over when C:\MUTest\host-HoldLock.exit appears or that process is gone.
3. Share-drop run, the same way with -Name host-ShareDrop and -Scenario ShareDrop. In each app's phase it closes the share to everyone for 20 seconds, closes every open file on it and ends every SMB session to this PC, then opens it again.
   Afterwards check the share isn't left blocked: Get-SmbShareAccess -Name AccessData should show no Deny line. If it does, run Unblock-SmbShareAccess -Name AccessData -AccountName Everyone -Force and tell me.
4. Report back each run's exit code and the whole RESULT.txt for each run.
```

---

## Afterwards

To remove the test share from VREVIEW-01 (as administrator):
`Remove-SmbShare -Name AccessData -Force`, then turn the File and Printer
Sharing firewall rules back off if you don't want them. C:\AccessData and
C:\MUTest on each PC hold only test copies and can be deleted.
