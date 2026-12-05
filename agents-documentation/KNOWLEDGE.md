# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

## Environment and commands

- **No automated test suite exists.** Planned command once it does:
  `Invoke-Pester -Path ./tests -Output Detailed` from the repo root.
  **Verified** (2026-12-04): repo file listing
- Lint: `Invoke-ScriptAnalyzer -Path . -Recurse` (no settings file).
  Baseline 2026-12-04 on the feature branch (PSScriptAnalyzer 1.25.0,
  PowerShell 7.6.10): 1 Warning `PSAvoidUsingEmptyCatchBlock` (line 262, in
  the new `CheckPendingReboot`), 2 Warning `PSAvoidUsingWMICmdlet` (lines
  164, 194), 2 Information `PSAvoidTrailingWhitespace`. **Verified** (2026-12-04)
- `#Requires -Modules OZOLogger,PSWindowsUpdate -Version 5.1
  -RunAsAdministrator`. PSWindowsUpdate is **not installed** on the human's
  workstation (2026-12-04), so the script can't even load there; tests must
  stub it. **Verified**: `Get-Module -ListAvailable`
- Tooling on the human's workstation 2026-12-04: PowerShell 7.6.10 and 5.1,
  PSScriptAnalyzer 1.25.0, Pester 6.2.0, OZOLogger 1.1.0. **Verified**

## Architecture and key facts

- One class, `OZOWSDMain`; its constructor runs everything. Order on the
  branch: `CheckDiskFreeSpace`, `SFCScanNow`, `DismRestoreHealth`,
  `FlushDNS`, `CycleNICs`, `RefreshGroupPolicy`, `WindowsUpdates`,
  `CheckPendingReboot`, then `RebootComputer($Reboot)`. **Verified**: code lines 44-67
- The branch adds `CheckDiskFreeSpace` (Win32_LogicalDisk, `DriveType = 3`,
  warning under 10% free, values rounded to 2 places) and
  `CheckPendingReboot` (registry keys `...\Component Based Servicing\RebootPending`,
  `...\WindowsUpdate\Auto Update\RebootRequired`, and the
  `PendingFileRenameOperations` value; logs only). **Verified**: branch diff
  against main (one file, 57 added lines)
- Windows Updates: checks that `catalog.update.microsoft.com` answers on
  HTTP, then `Get-WindowsUpdate` and `Install-WindowsUpdate -AcceptAll
  -IgnoreReboot` (PSWindowsUpdate). **Verified**: lines 212-238
- `-Reboot` calls `Restart-Computer -Force` at the end. **Verified**: line 280
- Refuses to run in a non-interactive session. If 64-bit Windows runs
  32-bit PowerShell, it starts 64-bit Windows PowerShell and stops itself.
  **Verified**: lines 76-94

## Pitfalls and fixes

- `[Boolean](Test-NetConnection ...)` (line 214) is always `$true`, because
  `Test-NetConnection` returns a result object even when the connection
  fails. The reachability check never fails. **Inferred**: use
  `-InformationLevel Quiet` or `.TcpTestSucceeded`
- `Get-WmiObject` (lines 164, 194) doesn't exist in PowerShell 7, but
  `#Requires -Version 5.1` lets the script start there, so NIC cycling and
  Group Policy refresh would fail on 7. Use `Get-CimInstance`. **Inferred**:
  PSScriptAnalyzer flags both lines
- `SupportsShouldProcess` is declared but never used; `-WhatIf` would still
  run SFC, DISM, adapter cycling and update installs. **Inferred**
- SFC and gpupdate run through `Start-Process` without exit-code checks
  (lines 101, 199), so "Repaired Windows (SFC)" is logged regardless of the
  outcome. **Inferred**
- The 32-to-64-bit relaunch (line 89) uses `$MyInvocation` inside a class
  method, which may not describe the script, and doesn't pass `-Reboot`
  on. **Hypothesis**
- `CycleNICs` disables every adapter that is up. Run over a remote session,
  the operator loses the connection; if re-enabling fails, the machine stays
  offline. **Inferred**
- Branch: `CheckDiskFreeSpace` has no `Try`/`Catch`, and it runs first in
  the constructor, so a CIM failure would abort every later task.
  **Inferred**. A disk reporting `Size` 0 would divide by zero. **Hypothesis**
- Branch: the empty `Catch` (line 262) is used for "value not present";
  `PendingFileRenameOperations` is often left set by ordinary software
  installs, so it can be a noisy signal. **Inferred**

## Developed expertise

- Script-level code runs on load and `#Requires -RunAsAdministrator` and
  `-Modules PSWindowsUpdate` also apply to dot-sourcing, so tests need a
  structural change or AST loading plus a stub PSWindowsUpdate module.
  Pester mocks may not reach commands called from class methods.
  **Hypothesis**: prove with a short spike
