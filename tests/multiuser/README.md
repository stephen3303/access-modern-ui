# Three-PC shared data file test

Checks that the Access programs work when three PCs use **one set of data files
on a network share at the same time**: that writes from different PCs don't get
lost or saved over each other, that record locks reach across PCs and clear,
that a PC carries on after the share drops, and that the data files come out
undamaged.

It drives the real released data files through each PC's own front end copy,
linked by UNC path, using the same database engine Access uses (DAO / ACE), so
it can run unattended on the three review VMs. It does not click through the
forms; the two hands-on checks at the end cover that.

## What it tests

| App | Release used | Data file on the share |
|---|---|---|
| MG (Message Generator) | newest under `Message-Generator\` (v1.4.1 on Dec 23) | `MG\MessageGenerator_be.accdb` |
| SABER | newest under `SABER\` (v1.8.0) | `SABER\SABER_be.accdb` |
| SPM | newest under `Submarine-Program-Manager\` (v1.5.0) | `SPM\Submarine-Program-Manager-Data.accdb` |

EG Access is retired (EG is web only) and ANCHOR-Access has no release yet, so
they are left out. Add an app to `$MuApps` in `MuCommon.ps1` to cover it.

## Layout

* Host: **VREVIEW-01**, sharing `C:\AccessData` as `\\VREVIEW-01\AccessData`.
  It is also one of the three users, through the UNC path like the others.
* Every PC: its own front end copies in `C:\MUTest\<App>`, linked to the share.
* Test rows go in two extra tables in each data file (`zz_mu_probe`,
  `zz_mu_counter`). The apps never read them. These are test copies of the
  release data; `_pristine` holds untouched copies to start over from.

## Run order

Leg 1 (start here):

1. **VREVIEW-01**, admin PowerShell: `Setup-Share.ps1 -ReleaseRoot <releases> -OpenFirewall`
2. **All three PCs**: `Install-TestCopy.ps1` (VREVIEW-02 and 03 can start first; they wait for the share)
3. **VREVIEW-02 and VREVIEW-03**: `Invoke-SharedWrites.ps1` (waits for a run)
4. **VREVIEW-01**: `Start-HostRun.ps1 -Scenario Basic` (starts the run 10 minutes later, takes part, then checks the result)

The result is in `\\VREVIEW-01\AccessData\_run\<run>\RESULT.txt`. Exit code 0
means pass (maybe with warnings), 1 a failure.

Leg 2 (after leg 1 passes), same setup, one run at a time:

* `HoldLock`: on VREVIEW-02 and 03 run `Invoke-SharedWrites.ps1`, then on
  VREVIEW-01 `Start-HostRun.ps1 -Scenario HoldLock`. VREVIEW-02 takes a record
  lock for 30 s in each app's phase; in the last phase its PowerShell ends while
  holding it, like a PC that froze. It exits with code 3 on purpose.
* `ShareDrop`: on VREVIEW-02 and 03 run `Invoke-SharedWrites.ps1` again, then on
  VREVIEW-01, in an **admin** PowerShell, `Start-HostRun.ps1 -Scenario ShareDrop`.
  In each phase the share is closed to everyone for 20 s, every open file on
  it is closed, and every SMB session to VREVIEW-01 is ended.

## Pass rules

Every run:

* every row a PC was told was saved is in the data file once, with its content
  intact, and no row a PC was told failed is there
* both shared counters equal the number of updates the PCs were told were saved
  (no lost updates); a network error mid-update counts as "unsure" either way
* the PCs really worked at the same time (overlap at least half a phase)
* no "damaged database" errors (3049, 3343); every table still opens
* once everyone has closed the file, the `.laccdb` lock file is gone and a
  compacted copy has the same rows in every table

Basic also needs no network errors, and writers giving up on a lock in under
1% of writes (a WARN if any). It WARNs if no write conflict happened, because
then the "someone saved since you read it" check wasn't exercised.

HoldLock: every other PC met the lock while it was held, no single operation
took over 30 s (one operation includes up to about 15 s of lock retries), and
every PC saved a counter update within 15 s of the lock being released, or of
the holder being killed.

ShareDrop: every PC was working again within 90 s of the share coming back.

## Not covered here (check by hand)

1. **Write conflict in the app itself.** Open the same record in the same app on
   two VMs, change it on both, save on one then the other. The second save
   should show the kit's "someone else changed this" message, not overwrite.
2. **Moving the data file.** The startup relink when the share path changes is
   covered by the moved-data-file relink tests (separate task); this test links
   by UNC path but doesn't move the share.

## Settings this changes on the VMs

`Setup-Share.ps1` makes a file share on VREVIEW-01, gives the share's users
change rights on `C:\AccessData`, and with `-OpenFirewall` turns on Windows
Firewall's File and Printer Sharing rules there. To undo:
`Remove-SmbShare -Name AccessData`, and turn the firewall rules back off.
`Install-TestCopy.ps1` only writes under `C:\MUTest`.

If the VMs aren't in a domain and a PC is refused, sign in to the share once
from that PC with `net use \\VREVIEW-01\AccessData /user:VREVIEW-01\<user>`
and type the password yourself when asked.

## Files

| Script | Where | What |
|---|---|---|
| `MuCommon.ps1` | (shared) | DAO helpers, lock retry, error kinds, app list |
| `Setup-Share.ps1` | host, admin, once | share, data files, test tables |
| `Install-TestCopy.ps1` | every PC, once | reach checks, front end copy, UNC relink |
| `New-MuRun.ps1` | host | sets up one run (Start-HostRun calls it) |
| `Invoke-SharedWrites.ps1` | every PC, each run | the concurrent writes and its log |
| `Invoke-ShareDrop.ps1` | host, admin | cuts the share off (Start-HostRun calls it) |
| `Test-SharedResult.ps1` | host | checks data files against every log |
| `Start-HostRun.ps1` | host, each run | runs the four above in order |
| `Run-Logged.ps1` | any PC | starts a long step in its own window with a log and an exit-code file |

## What the Access programs had before this (Dec 15, 2026)

None of them tested two or more PCs on one data file. The kit's lock and
conflict tests run inside one Access session, faking the other user; MG's split
review says its second-front-end test "does not establish native simultaneous
editing", and its `SPLIT-DATABASE.md` lists multiuser edits as still needing
runtime checks. SABER and SPM have their own startup relink and no multi-user
test.
