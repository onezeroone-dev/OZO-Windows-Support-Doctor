# OZO Windows Support Doctor: onboarding plan (variant 1)

Status: **Done** 2026-12-13. Approved 2026-12-12 (D3); v1.1.0 released (now v1.1.1); the lab run is in STATUS.md.

Written by Pshelly on 2026-12-04.

## Scope

`ozo-windows-support-doctor.ps1` as it stands on
`feature/windows-health-maintenance-tasks` (289 lines; v1.0.0 published to
the PowerShell Gallery, plus the branch's two new methods), README and
CHANGELOG. The script name, `-Reboot`, the task order and the logging
destinations must keep working for existing callers.

## (a) Read and understand

Done on 2026-12-04 at onboarding depth; see [../KNOWLEDGE.md](../KNOWLEDGE.md).
To settle with the human:
1. Are `CheckDiskFreeSpace` and `CheckPendingReboot` complete in intent?
   Should a pending reboot influence `-Reboot`, or stay informational?
2. Is the script meant for hands-on use at the console only (it refuses
   non-interactive sessions), or also over remote sessions, where cycling
   adapters cuts the operator off?
3. Supported PowerShell targets: 5.1 only (then say so with
   `#Requires -PSEdition Desktop`) or 5.1 and 7 (then replace the WMI
   cmdlets).

## (b) Initial code review (Pshelly)

**Order:** the branch's two new methods first, because they are what merges
next, then the rest of the script.

**Tooling:** `Invoke-ScriptAnalyzer -Path . -Recurse` (baseline: 3 Warning,
2 Information); propose a `PSScriptAnalyzerSettings.psd1`. Parse check on
`pwsh` and `powershell.exe`.

**What I'll check:** honest success and failure for every task (external
tool exit codes: `sfc` and `gpupdate`; DISM's `RestartNeeded` result; update
install results); one failing task never aborts the rest; `-WhatIf` via
`ShouldProcess`, with `ConfirmImpact` High on `Restart-Computer` and adapter
cycling; the network reachability test; WMI versus CIM; the 32-to-64-bit
relaunch (path, arguments, `-Reboot` passed on); `Install-WindowsUpdate
-AcceptAll` scope (drivers, feature updates); `Set-StrictMode`; logging
text.

**Preliminary observations** (from reading; confirm with mocked repros in M2):

| Severity | Location | Observation |
|---|---|---|
| Must fix | `ozo-windows-support-doctor.ps1:33` | `-WhatIf` is advertised but SFC, DISM, adapter cycling and update installs still run. |
| Must fix | `:214` | `[Boolean](Test-NetConnection ...)` is always true; the reachability check never fails. |
| Must fix | `:164`, `:194` | `Get-WmiObject` isn't in PowerShell 7, which `#Requires -Version 5.1` allows. |
| Must fix | `:126` (branch) | `CheckDiskFreeSpace` is unguarded and runs first; a CIM error aborts every later task. |
| Should fix | `:101`, `:199` | `sfc` and `gpupdate` exit codes ignored; "Repaired" logged regardless. |
| Should fix | `:89` | Relaunch uses `$MyInvocation` inside a class method and drops `-Reboot` (Hypothesis). |
| Should fix | `:262` (branch) | Empty `Catch` (PSScriptAnalyzer warning); test for the value instead. |
| Should fix | `:256` (branch) | `PendingFileRenameOperations` alone is a noisy pending-reboot signal (ask Linny). |
| Consider | `:158-190` | Cycling every active adapter can strand a remotely managed machine. |
| Consider | `:132` (branch) | Division by zero if a disk reports `Size` 0 (Hypothesis). |

**Output:** a review grouped **must fix / should fix / consider** with
`path:line`, what, why and the fix as code. No code changes until the human
picks which findings to act on; each bug fix gets a test that fails first.

## (c) Comments and documentation pass (with Commela)

After M2. Commela checks the OZO house comment style (the new methods
mostly follow it), the help block (`.SYNOPSIS` "See description", no
`.EXAMPLE`; typos "configuation", "Rebooot"), and the README: add the two
new checks to the task list, alt text for the screenshot, and README
credits. Documentation-only changes need a parse check, not a test run.

## (d) Automated tests (CRITICAL: none exist)

**Testability first:** the constructor runs every task, the script runs on
load, and `#Requires` demands elevation and PSWindowsUpdate (not installed on
the human's workstation). Run a short spike to see whether Pester mocks
reach commands called from class methods (Hypothesis that they may not).
Then either move each task into a plain function the class calls (preferred;
same CLI, single file), or load definitions via the AST in tests. Provide a
stub PSWindowsUpdate module in the test folder so unit tests never need the
real one.

**Unit tests (run anywhere, unelevated):** mock `Get-CimInstance`,
`Test-Path`, `Get-ItemProperty`, `Start-Process`, `Repair-WindowsImage`,
`Clear-DnsClientCache`, `Get-NetAdapter`, `Disable-NetAdapter`,
`Enable-NetAdapter`, `Test-NetConnection`, `Get-WindowsUpdate`,
`Install-WindowsUpdate`, `Restart-Computer` and `New-OZOLogger`. Cases:
- `CheckDiskFreeSpace`: below, at and above 10%; several disks; no fixed
  disks; CIM error does not stop later tasks; zero size.
- `CheckPendingReboot`: each of the three signals alone, none, and the
  registry value missing.
- Each task logs failure when its command fails or returns non-zero.
- Network check fails when the catalog is unreachable (fails on current code).
- `-Reboot` calls `Restart-Computer` once; without it, never; `-WhatIf`
  changes nothing.
- Non-interactive session and 32-bit-on-64-bit paths.

**Integration tests (tagged `Integration`, only when asked):** a real run
changes the machine (SFC/DISM repairs, adapter resets, update installs,
optional reboot), so run it on the lab **client VM**
(`~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`; domain-joined Windows 11
Enterprise Evaluation, expires 2026-12-27), which also exercises the Group
Policy path for real. Never on the human's workstation. Not started for this
task.

**Command:** `Invoke-Pester -Path ./tests -Output Detailed`; add it to the
README and KNOWLEDGE.md. Contesta audits once the suite is meant to be
complete.

## (e) Finish the in-progress branch work (M5)

1. Apply the agreed review fixes to `CheckDiskFreeSpace` and
   `CheckPendingReboot`, with their unit tests.
2. README: add both checks to the task list. CHANGELOG: new entry.
   PSScriptInfo: bump to 1.1.0 (new, additive behaviour; no change to
   parameters or existing tasks).
3. Consultant drafts the squash-merge message when the human is ready.

## Teammates

- **Linny (matters here):** whether this maintenance sequence is sound
  practice (SFC before or after DISM; adapter cycling at all; forcing
  `gpupdate`), which pending-reboot signals are trustworthy, and the 10%
  free-space threshold.
- **PaulBlart (matters here):** the script runs elevated and installs every
  pending update through PSWindowsUpdate, a third-party Gallery module
  required at run time, then may force a reboot. Worth a review of the
  module trust, `-AcceptAll` scope, and the relaunch with
  `-ExecutionPolicy Bypass`.

## Done when

M2 to M5 are marked done in PLAN.md with evidence, PSScriptAnalyzer is clean
at Warning and above, and Contesta's run is recorded.
