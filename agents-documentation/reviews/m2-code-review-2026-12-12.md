# M2 code review: ozo-windows-support-doctor.ps1 (2026-12-12)

Reviewer: Pshelly. Scope: plan section (b) of
[../plans/ozo-windows-support-doctor-onboarding-plan-1.md](../plans/ozo-windows-support-doctor-onboarding-plan-1.md),
against `development` at `4e8fd01` (v1.0.0 plus the branch's
`CheckDiskFreeSpace` and `CheckPendingReboot`). Line numbers are those of
`ozo-windows-support-doctor.ps1` (289 lines). No code was changed.

Decisions taken into account (consultant, 2026-12-12): Windows PowerShell 5.1
only with `#Requires -PSEdition Desktop`; restructure into plain functions
like OZO-Windows-Event-Log-Provider-Setup, keeping the file name, `-Reboot`
and the task order; interactive use keeps working with no new switches; exit
codes 0/1/3010.

## Summary

| Severity | Count |
|---|---|
| Must fix | 7 |
| Should fix | 14 |
| Consider | 9 |

The plan's ten preliminary observations: 6 **confirmed** (3 of them
promoted to must fix), 2 **refined** (the facts differ from what the plan
said), 1 **superseded** by the 5.1-only decision, 1 kept as a question.
Three must-fix bugs are new: `-Reboot` reboots even when the script refused
to run (MF1), the DHCP renewal picks the wrong adapter (MF5), and no failure
ever reaches the exit code (MF7).

## How the findings were checked

- Repro scripts are outside the repo, in
  `C:\Users\aliev\AppData\Local\Temp\pshelly-wsd\` (`probe1.ps1` to
  `probe4.ps1`). All ran unelevated in Windows PowerShell 5.1.26100.9818,
  started with `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File ...`.
  Nothing changed the machine: probe 2 ran under `-WhatIf`, and its only
  state-changing call (`Disable-NetAdapter`) targeted an adapter name that
  doesn't exist. Probe 3 only read adapter configuration.
- PSWindowsUpdate is **not installed** on the workstation, so everything about
  its behaviour below is Inferred or Hypothesis, to be checked on the lab
  client VM.
- Labels: **Verified** (observed, with the probe named), **Inferred**
  (reasoned or read in documentation), **Hypothesis** (to be tested).

## Tooling

- `Invoke-ScriptAnalyzer -Path . -Recurse` (PSScriptAnalyzer 1.25.0, pwsh
  7.6.11): 3 Warning (`PSAvoidUsingEmptyCatchBlock` :262,
  `PSAvoidUsingWMICmdlet` :164 and :194), 2 Information
  (`PSAvoidTrailingWhitespace` :19 and :22). Same as the 2026-12-04 baseline.
- With the model's `PSScriptAnalyzerSettings.psd1` (`Severity = Error,
  Warning`): the same 3 Warnings. Proposal: copy that settings file
  unchanged; SF1 and SF5 clear all three.
- Parse: 0 errors in pwsh 7.6.11 and 0 in Windows PowerShell 5.1
  (`[Parser]::ParseFile`).

## Preliminary table from the plan

| # | Plan said | Verdict | Evidence | Now |
|---|---|---|---|---|
| 1 | `-WhatIf` advertised but SFC, DISM, NIC cycling, updates still run (:33) | **Confirmed, refined** | Probe 2: `Start-Process` and `Repair-WindowsImage` have no `-WhatIf` on 5.1, so SFC, gpupdate and DISM run; `.RenewDHCPLease()` is a .NET call. `Clear-DnsClientCache`, `Disable-NetAdapter`, `Enable-NetAdapter` and `Restart-Computer` **do** honour the script's `-WhatIf` from a class method. Updates: Hypothesis. | MF3 |
| 2 | `[Boolean](Test-NetConnection ...)` always true (:214) | **Confirmed** (Verified) | Probe 2: unresolvable name and `192.0.2.1` both give `[Boolean]` True with `TcpTestSucceeded` False. | MF4 |
| 3 | `Get-WmiObject` isn't in PowerShell 7 (:164, :194) | **Superseded; the fact is refuted** | pwsh 7.6.11 resolves `Get-WmiObject` through the Windows PowerShell compatibility proxy (`remoteIpMoProxy_MicrosoftPowerShellManagement_3.1.0.0`) and the call works, but it returns deserialized objects, so `.RenewDHCPLease()` (:170) would fail there (Inferred). Moot under `#Requires -PSEdition Desktop`; still replace with CIM for PSScriptAnalyzer and MF5. | SF1 |
| 4 | `CheckDiskFreeSpace` unguarded; a CIM error aborts every later task (:126) | **Refined** | Probe 2: a `Get-CimInstance` failure inside a class method is non-terminating; the loop sees nothing and the constructor carries on, so the check is skipped **silently** (SF11). What does abort every later task is the division (row 10). | MF6, SF11 |
| 5 | `sfc`, `gpupdate` exit codes ignored (:101, :199) | **Confirmed** (by reading; `Start-Process -Wait` without `-PassThru`) | | SF2 |
| 6 | Relaunch uses `$MyInvocation` in a class method and drops `-Reboot` (:89) | **Confirmed, promoted** (Verified) | Probe 1 and 3: `$MyInvocation.MyCommand.Definition` is empty in a class constructor and in a method. Probe 4: `powershell.exe -File ""` fails at once ("Processing -File '' failed: The path is not of a legal form"), exit -196608, which `Start-Process -Wait` drops. | MF2 |
| 7 | Empty `Catch` (:262) | **Confirmed** (PSScriptAnalyzer) | | SF5 |
| 8 | `PendingFileRenameOperations` alone is noisy (:256) | **Kept** (Inferred) | Needs an endpoint engineer's view. | SF6, For Dinny |
| 9 | Cycling every adapter can strand a remote machine (:158-190) | **Kept, as a question** | See Q2 and C3, C9. | Q2 |
| 10 | Division by zero if `Size` is 0 (:132) | **Confirmed, promoted** (Verified) | Probe 1: `$null / $null` throws "Attempted to divide by zero"; the exception leaves the constructor, the script carries on and exits 0. | MF6 |

## Relaunch defects (STATUS.md, "Found from another repo")

All six confirmed; folded into MF2 and SF8.

| Defect | Verdict |
|---|---|
| `Start-Process -Wait` without `-PassThru` drops the child's exit code | Confirmed by reading :89; probe 4 shows the child failing with -196608 while the parent would carry on |
| `powershell.exe` path from `$Env:SystemRoot` | Confirmed :89; the same pattern starts `sfc.exe` (:101) and `gpupdate.exe` (:199) elevated (SF8) |
| `-NonInteractive` always passed | Confirmed :89 |
| `-WindowStyle Hidden` with `-NoNewWindow` hides the shared console | Inferred, **not tested** (it would hide a window on the human's desktop); test on the lab VM |
| No parameters passed; `$MyInvocation` empty in a class method | **Verified** (probes 1, 3, 4): the child never runs the script at all |
| No relaunch-loop guard | Confirmed by reading |

## Must fix

### MF1: `-Reboot` reboots even when the script refused to run

- **Where:** `ozo-windows-support-doctor.ps1:66` (outside the `If` at :52).
- **What:** `RebootComputer($Reboot)` runs whatever `ValidateEnvironment`
  returned. In a non-interactive session, the script logs "Please run this
  script in an interactive session", does no maintenance, then reboots. On
  32-bit PowerShell, the child fails at once (MF2) and the parent reboots
  with no maintenance done.
- **Why:** a reboot the operator asked for as the last step of maintenance
  happens without the maintenance; on a machine where a scheduled or
  deployed run is refused every time, it reboots every time.
- **Fix:** the main function returns before the reboot step on any refusal:

  ```powershell
  If ((Test-OZOInteractiveSession) -eq $false) {
      Write-OZOLog -Message "Please run this script in an interactive session." -Level "Error"
      return 1
  }
  ```

  and the 32-bit path never reaches `Invoke-OZOSupportDoctor` (MF2).
- **Test (fails on old code):** with `Test-OZOInteractiveSession` mocked
  false and `-Reboot`, `Should -Invoke Restart-Computer -Times 0` and exit
  code 1. Same with `Test-OZOWow64Process` mocked true and the relaunch
  mocked to return 0: `Restart-Computer` never called in the parent.

### MF2: the 32-bit to 64-bit relaunch never runs the script

- **Where:** :86-91.
- **What:** `$MyInvocation.MyCommand.Definition` is empty in a class method
  (Verified, probe 3), so the child gets `-File ""` and fails at once
  (Verified, probe 4). Even with a path: no `-Reboot`, `-WhatIf`,
  `-Confirm` or `-Verbose` passed on; exit code dropped; `-NonInteractive`
  forced; path from `$Env:SystemRoot`; no loop guard.
- **Why:** from 32-bit Windows PowerShell on 64-bit Windows (a 32-bit RMM
  agent, or the SysWOW64 shortcut) the script does nothing, logs "Finished",
  exits 0, and reboots if asked (MF1).
- **Fix:** copy the model's four functions
  (`ozo-windows-event-log-provider-setup.ps1:116-262`): `Test-OZOWow64Process`,
  `Get-OZORelaunchArgument` (switch list `Reboot`, `WhatIf`, `Confirm`,
  `Verbose`, `Debug`), `Invoke-OZOProcess`, `Invoke-OZO64BitRelaunch` (marker
  variable `OZO_WSD_RELAUNCHED`). Main block as the model's (:1653-1678),
  with `$PSCommandPath` and `$PSBoundParameters` from script scope.
- **Tests (fail on old code):** port the model's R1-R5 (argument building:
  each switch passed only when true; path quoted; `-NonInteractive` only when
  the host had it; loop guard returns 1; missing script file returns 1) and
  W64a-c (real runs from `C:\Windows\SysWOW64\WindowsPowerShell\v1.0\powershell.exe`
  of a sandbox copy whose task functions are stubbed: the child runs, gets
  `-Reboot`, and its exit code comes back). On old code W64 fails: the child
  never runs.

### MF3: `-WhatIf` still runs SFC, DISM, gpupdate, the DHCP renewal and (probably) update installs

- **Where:** :33 declares `SupportsShouldProcess`; nothing calls
  `ShouldProcess`. Unprotected calls: :101 (`Start-Process` sfc), :115
  (`Repair-WindowsImage`), :170 (`.RenewDHCPLease()`), :199 (`Start-Process`
  gpupdate), :221 (`Install-WindowsUpdate`, Hypothesis).
- **What:** Verified in probe 2 (5.1, script run with `-File ... -WhatIf`,
  calls from a class constructor): `Start-Process` and `Repair-WindowsImage`
  have no `WhatIf` parameter on 5.1; `Clear-DnsClientCache`,
  `Disable-NetAdapter`, `Enable-NetAdapter` and `Restart-Computer` print
  "What if:" and do nothing. PSWindowsUpdate's cmdlets are compiled and its
  install prompts for confirmation without `-AcceptAll`, so it probably
  honours `-WhatIf` (Hypothesis; check on the lab VM).
- **Why:** an operator who tries `-WhatIf` first gets a full SFC and DISM
  repair and a forced Group Policy refresh.
- **Fix:** each state-changing task is an advanced function with
  `SupportsShouldProcess` and `ConfirmImpact = 'Medium'` (see Q3), and wraps
  its own work; the script's `-WhatIf` reaches script-defined functions
  through `$WhatIfPreference`:

  ```powershell
  Function Invoke-OZOSystemFileCheck {
      [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
      [OutputType([PSCustomObject])]
      Param ()
      [String] $Sfc = Join-Path -Path (Get-OZOSystemPath) -ChildPath "sfc.exe"
      If ($PSCmdlet.ShouldProcess("Windows system files", "Scan and repair (sfc /scannow)") -eq $false) {
          return (New-OZOTaskResult -Task "SFC" -Status "Skipped")
      }
      ...
  }
  ```

  The DHCP renewal becomes `Invoke-CimMethod -InputObject $Config -MethodName RenewDHCPLease`,
  which honours `-WhatIf` (pitfall: it also does for reads, so pass
  `-WhatIf:$false` on any read-only CIM method). Read-only steps
  (`Get-CimInstance`, registry reads, the catalog test, `Get-WindowsUpdate`)
  still run under `-WhatIf` and log, as in the model.
- **Test (fails on old code):** with every command mocked, run with
  `-WhatIf`: `Should -Invoke Invoke-OZOProcess -Times 0`,
  `Repair-WindowsImage -Times 0`, `Invoke-CimMethod -Times 0`,
  `Install-WindowsUpdate -Times 0`, `Restart-Computer -Times 0` (with
  `-Reboot`). Plus one real `powershell.exe -File` run of the sandbox copy
  with `-WhatIf` (pitfall: 5.1 sets a global `$WhatIfPreference` under
  `-File`, which in-process tests don't reproduce).

### MF4: the update catalog check never fails

- **Where:** :214.
- **What:** `Test-NetConnection` always returns a `TestNetConnectionResult`,
  so `[Boolean](...)` is True even when the connection failed (Verified,
  probe 2: `TcpTestSucceeded` False, `[Boolean]` True).
- **Why:** offline, the "Unable to reach the Windows Updates catalog"
  branch is dead; `Get-WindowsUpdate` runs and its failure is reported as
  "Unable to query", which hides the real cause.
- **Fix:**

  ```powershell
  $Result = Test-NetConnection -ComputerName $CatalogHost -Port 80 -WarningAction SilentlyContinue -ErrorAction Stop
  If ($Result.TcpTestSucceeded -ne $true) { ... unreachable ... }
  ```

  in a `Test-OZOUpdateCatalog` function returning `[Boolean]`, with its own
  `Try`/`Catch`.
- **Test (fails on old code):** mock `Test-NetConnection` returning
  `[PSCustomObject]@{ TcpTestSucceeded = $false }`: the unreachable warning
  is logged and `Should -Invoke Get-WindowsUpdate -Times 0`. The old code
  calls `Get-WindowsUpdate`.

### MF5: the DHCP renewal picks the wrong adapter

- **Where:** :164.
- **What:** `Win32_NetworkAdapterConfiguration.Index` is matched against
  `MSFT_NetAdapter.ifIndex`. They are different numbers; the matching
  property is `InterfaceIndex`. Verified on the workstation (probe 3,
  read-only): `Ethernet` (ifIndex 20, DHCP) matches **no** configuration by
  `Index`, so its lease is never renewed; `vEthernet (Zen Astronave)`
  (ifIndex 5) matches the **Bluetooth PAN** adapter by `Index`, which has
  DHCP on, so the script renews the Bluetooth adapter's lease instead;
  `vEthernet (OZO Lab NAT)` matches `WAN Miniport (IP)`.
- **Why:** the DHCP step silently does nothing for the adapter the operator
  cares about, or acts on an unrelated one.
- **Fix:** filter at the provider, by the right key, with CIM (also clears
  `PSAvoidUsingWMICmdlet`):

  ```powershell
  $Config = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter ("InterfaceIndex = " + [Int32]$Adapter.ifIndex) -ErrorAction Stop
  If ($null -ne $Config -and $Config.DHCPEnabled -eq $true) {
      $Renew = Invoke-CimMethod -InputObject $Config -MethodName RenewDHCPLease -ErrorAction Stop
      # ReturnValue 0 = success; anything else is a failure to log
  }
  ```

- **Test (fails on old code):** mock `Get-NetAdapter` returning one adapter
  with `ifIndex = 20`; mock `Get-CimInstance` honouring `-Filter`, with two
  configurations (`Index = 20, InterfaceIndex = 7, DHCPEnabled = $true` and
  `Index = 3, InterfaceIndex = 20, DHCPEnabled = $true`). Assert
  `Invoke-CimMethod` is called once, with the configuration whose
  `InterfaceIndex` is 20.

### MF6: a disk with no size aborts every later task, and the reboot

- **Where:** :128-132 (and :54, first in the run).
- **What:** `$disk.FreeSpace / $disk.Size` throws when `Size` is 0 or `$null`
  (Verified, probe 1). The exception leaves `CheckDiskFreeSpace` and the
  constructor; SFC, DISM, DNS, NICs, Group Policy, updates, the pending-reboot
  check and the reboot are all skipped, and the script exits 0. A
  `DriveType = 3` volume with a null `Size` is realistic: a BitLocker-locked
  data volume or a RAW volume with a drive letter (Inferred).
- **Why:** the newest check, run first, can silently disable the whole
  script on some machines.
- **Fix:** skip and warn on a disk without a usable size; and in the main
  function, run each task in its own `Try`/`Catch`, so no task can stop the
  others:

  ```powershell
  If ($null -eq $Disk.Size -or [UInt64]$Disk.Size -eq 0) {
      Write-OZOLog -Message ("Drive " + $Disk.DeviceID + " reports no size (locked or unformatted); skipping.") -Level "Warning"
      continue
  }
  ```

  ```powershell
  ForEach ($Task in $Tasks) {
      Try { $Results.Add((& $Task)) }
      Catch { Write-OZOLog -Message ("Unexpected error in " + $Task + ": " + $_.Exception.Message) -Level "Error"; $Results.Add((New-OZOTaskResult -Task $Task -Status "Failed")) }
  }
  ```

- **Test (fails on old code):** `Get-CimInstance` mocked to return disks
  with `Size = 0` and `Size = $null` next to a normal one: a Warning for each,
  an Information line for the normal one, and `Should -Invoke` on the next
  task (`Invoke-OZOProcess` for SFC) once. A second test makes one task throw
  and asserts every later task still runs and the exit code is 1.

### MF7: no failure ever reaches the exit code

- **Where:** :289 (no `exit`); every `Catch` only logs.
- **What:** the script never calls `exit`, so under `-File` it always
  exits 0 (unless `#Requires` refuses it). An exception escaping
  `[OZOWSDMain]::new()` is statement-terminating only and also exits 0
  (pitfall "An exception that escapes a class constructor can exit 0";
  reproduced in probe 1). OZO scripts exit 0, 1 or 3010.
- **Why:** an operator or a calling tool can't tell a clean run from one
  where SFC, DISM or the updates failed.
- **Fix:** see "Exit codes" under Proposed design. Main block as the
  model's: `Try` around the dispatch, `Catch` logs and sets 1, then
  `exit $ExitCode`; add the `$Host.SetShouldExit($ExitCode)` guard used in
  `ozo-ad-manage-directory-objects.ps1` when this script is the `-File`
  target (SF13).
- **Test (fails on old code):** `ExitCode.Tests.ps1`, real
  `powershell.exe -File` runs of a stubbed sandbox copy (model pattern): all
  tasks succeed and no reboot pending: 0; one task fails: 1; reboot pending
  and no `-Reboot`: 3010 (if Q1 is accepted); `-WhatIf`: 0; a task stub that
  throws: 1. Use a sentinel `$LASTEXITCODE` before each call (pitfall).

## Should fix

### SF1: `#Requires` lines and WMI cmdlets

- **Where:** :1, :164, :194.
- **What / why:** one combined line; no `-PSEdition Desktop` (decided);
  `Get-WmiObject` flagged by PSScriptAnalyzer (2 Warnings). In pwsh it runs
  through the compatibility proxy and returns deserialized objects (table
  row 3).
- **Fix:** separate lines, `-RunAsAdministrator` first and exact, so the
  sandbox copy can drop line 1 as in the model:

  ```powershell
  #Requires -RunAsAdministrator
  #Requires -Version 5.1
  #Requires -PSEdition Desktop
  #Requires -Modules OZOLogger, PSWindowsUpdate
  ```

  `:194` becomes `(Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).PartOfDomain`.
- **Test:** `File.Tests.ps1`: line 1 is exactly `#Requires -RunAsAdministrator`;
  the AST has `RequiredPSEditions` = `Desktop`; no `Get-WmiObject` command in
  the AST. Old code fails all three.

### SF2: SFC and gpupdate success is assumed

- **Where:** :101-103, :199-201.
- **What:** `Start-Process -Wait` doesn't fail on a non-zero exit code, so
  "Repaired Windows (SFC)" and "Refreshed computer policy" are logged
  whatever happened. `Start-Process -PassThru` on 5.1 also gives a null
  `ExitCode` unless `.Handle` is read (pitfall).
- **Fix:** start both through the model's `Invoke-OZOProcess` (returns the
  real exit code) and log it: 0 is success, anything else a Warning with the
  code, and the task's status is Failed. **Uncertain:** `sfc.exe`'s exit
  codes aren't documented by Microsoft that I could rely on; whether it
  returns non-zero after a successful repair is a **Hypothesis** to check on
  the lab VM before exit 1 depends on it. `gpupdate` returns non-zero on
  failure (Inferred).
- **Test (fails on old code):** `Invoke-OZOProcess` mocked to return 1 for
  `sfc.exe`: a Warning containing "exit code 1", no "Repaired" line, task
  status Failed. Same for `gpupdate.exe`.

### SF3: DISM can prompt for a restart mid-run, and its result is ignored

- **Where:** :115.
- **What:** `Repair-WindowsImage` has `-NoRestart` (Verified, `Get-Command`)
  and returns `ImageObjectWithState` with `RestartNeeded` and
  `ImageHealthState`. Without `-NoRestart` it can ask the operator to
  restart before the remaining tasks run (Inferred from the cmdlet's
  documentation of `-NoRestart`). The output is also discarded.
- **Fix:** `$Image = Repair-WindowsImage -Online -RestoreHealth -NoRestart -ErrorAction Stop`;
  Failed when `ImageHealthState` isn't `Healthy`; `RestartNeeded` feeds the
  pending-reboot result (3010, Q1).
- **Test (fails on old code):** `Should -Invoke Repair-WindowsImage -ParameterFilter { $NoRestart }`;
  a mock returning `RestartNeeded = $true` makes the run exit 3010 with no
  `-Reboot`; `ImageHealthState = 'Repairable'` gives a Warning and exit 1.

### SF4: "Installed Windows updates" whatever the results

- **Where:** :218-223.
- **What:** PSWindowsUpdate reports per-update results as objects (a
  `Result` such as `Installed` or `Failed`) and doesn't throw when one
  update fails (Inferred; **Hypothesis** on the exact property names). The
  success line is logged regardless, and the update list isn't logged.
- **Fix:** capture the output, log each update's KB and result, mark
  Failed when any result isn't `Installed` (or `Downloaded` with a reboot
  pending), and feed any reboot-required flag into the pending-reboot result.
  Confirm the object shape on the lab VM first.
- **Test (fails on old code):** stubbed `Install-WindowsUpdate` returning
  `[PSCustomObject]@{ KB = "KB1"; Title = "x"; Result = "Failed" }`: a Warning
  naming KB1, no "Installed Windows updates", exit 1.

### SF5: empty `Catch` used for "value not present"

- **Where:** :254-264.
- **Fix:** read the value without an exception:

  ```powershell
  $Value = (Get-Item -LiteralPath "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -ErrorAction Stop).GetValue("PendingFileRenameOperations")
  If ($null -ne $Value -and @($Value).Count -gt 0) { ... }
  ```

  behind a small `Get-OZORegistryValue` wrapper so tests mock one function.
- **Test:** PSScriptAnalyzer clean (old code: 1 Warning); wrapper mocked to
  return `$null`, `@()` and `@("\??\C:\x", "")`: pending only for the last.

### SF6: pending-reboot signals

- **Where:** :244-264.
- **What:** `PendingFileRenameOperations` is set by many ordinary
  installers, so it fires often (Inferred); other well-known signals are
  missing (`Component Based Servicing\RebootInProgress` and
  `PackagesPending`, `WindowsUpdate\Services\Pending`,
  `HKLM:\SOFTWARE\Microsoft\Updates\UpdateExeVolatile`, a pending computer
  rename, a pending domain join). If Q1 makes a pending reboot exit 3010,
  the choice of signals starts to matter.
- **Fix:** keep the three for now; return which signals fired
  (`[PSCustomObject]@{ Pending; Signals }`) and log them, so operators can
  see why. Ask Dinny (For Dinny) before adding or dropping any.
- **Test:** each signal alone, none, all; the log names the signals.

### SF7: adapter cycling: later tasks race the network coming back; a failed re-enable strands the machine

- **Where:** :158-190.
- **What:** `Enable-NetAdapter` returns before the link and DHCP are back,
  and the next tasks (`gpupdate`, the catalog check) need the network at once
  (Inferred), so they can fail falsely. A failed re-enable is a Warning and
  the machine stays offline. `-Confirm:$false` (:174, :178) overrides an
  operator's `-Confirm`. The DHCP renewal before disabling is probably
  pointless, since disabling drops the lease and enabling starts DHCP again
  (Inferred; For Dinny).
- **Fix:** after re-enabling, wait for `Status -eq 'Up'` (poll, 60-second
  limit, then a Warning); on a failed re-enable, retry once, then log an
  Error and mark Failed. Use the task function's own `ShouldProcess` instead
  of `-Confirm:$false`.
- **Test:** `Get-NetAdapter` mocked to return `Disconnected` twice then
  `Up`: the task waits (inject the poll interval and limit as parameters so
  the test runs in milliseconds; the pitfall on retry loops under a mocked
  clock applies); always `Disconnected`: a Warning after the limit;
  `Enable-NetAdapter` throwing twice: an Error, status Failed, exit 1.

### SF8: executables started from `$Env:SystemRoot` in an elevated script

- **Where:** :89, :101, :199.
- **What / why:** the model's PaulBlart L2: the path comes from the process
  environment, which unelevated code can influence, and the script runs
  elevated.
- **Fix:** `Get-OZOSystemPath` returning
  `[Environment]::GetFolderPath([Environment+SpecialFolder]::System)`; the
  relaunch uses `GetFolderPath('Windows')` + `Sysnative` as the model does.
- **Test:** AST check: no `$env:SystemRoot` or `$env:windir` anywhere in the
  script; with `Get-OZOSystemPath` mocked to a TestDrive path,
  `Invoke-OZOProcess` receives `<that path>\sfc.exe`.

### SF9: no `Set-StrictMode`

- **Fix:** `Set-StrictMode -Version Latest` after `param`, as in the model.
  Every optional property read (PSWindowsUpdate output, CIM properties,
  registry values) then needs a test under strict mode.
- **Test:** `File.Tests.ps1` asserts the statement; the unit tests load the
  functions under strict mode.

### SF10: failure logs drop the error

- **Where:** :106, :120, :154, :204, :226, :233 (only :187 includes `$_`).
- **Fix:** append `$_.Exception.Message` to every failure message.
- **Test:** for each task, its command mocked to throw `"boom"`: the logged
  Warning contains `boom`.

### SF11: a CIM failure silently skips the disk check

- **Where:** :126.
- **What:** Verified (probe 2): the error is non-terminating, the loop gets
  nothing, nothing is logged by the script.
- **Fix:** `-ErrorAction Stop` inside `Try`; Warning "Unable to read disk
  free space: ...". No disks at all is also worth an Information line.
- **Test:** `Get-CimInstance` mocked to throw: one Warning, and the next
  task still runs.

### SF12: a failed `Restart-Computer` is unhandled

- **Where:** :280.
- **Fix:** `Try { Restart-Computer -Force -ErrorAction Stop } Catch { Error; return 1 }`.
- **Test:** mocked to throw: an Error logged, exit 1 (old code: exit 0).

### SF13: `#Requires -Modules PSWindowsUpdate` may turn `exit 1` into 0

- **Where:** :1.
- **What:** **Hypothesis.** Pitfall: a `#Requires` module that calls a
  function or script block while loading makes `exit N` report 0 under
  `-File` (seen with ImportExcel and PowerShellGet; OZOLogger is fine).
  PSWindowsUpdate isn't installed here, so I couldn't check it, and a stub
  that loads quietly can't catch it.
- **Fix:** add the `$Host.SetShouldExit($ExitCode)` guard (cheap, harmless)
  and check on the lab client VM with the real module: a three-line script
  with that `#Requires` and `exit 1`, run with `powershell.exe -File`.
- **Test:** Integration-tagged, on the lab VM only.

### SF14: help block (for Commela, M3)

`.SYNOPSIS` is "See description"; no `.EXAMPLE`, `.OUTPUTS` (exit codes),
`.PARAMETER WhatIf`/`Confirm`; typos "configuation" (:51) and "Rebooot"
(:274); README task list lacks the two new checks. Documentation-only; parse
check after.

## Consider

- **C1** `ValidateConfiguration` (:69-74) always returns true (template
  leftover, no configuration). Drop it in the restructure; no test needed.
- **C2** `gpupdate /force` (:199) also refreshes **user** policy for the
  elevated account, often a different admin account, while the log says
  "Refreshing computer policy"; it can also stop at a "OK to log off? (Y/N)"
  prompt (Inferred). `/target:computer /force` would match the message, but
  changes behaviour: consultant and Dinny.
- **C3** Every adapter that is up is cycled, including Hyper-V `vEthernet`
  adapters: on this workstation four are up (probe 3), so a run would cut off
  WSL and the lab VMs. `Get-NetAdapter -Physical` would avoid it; a
  behaviour change (Q2).
- **C4** `Install-WindowsUpdate -AcceptAll` (:221) installs everything
  offered, drivers included (Inferred). Scope is a decision for the
  consultant with PaulBlart, not a code fix.
- **C5** The closing line "Operator did not provide the Reboot parameter.
  Recommend rebooting at the next opportunity." (:283) appears even when no
  reboot is pending. Tying it to the pending-reboot result changes log text
  (Q5).
- **C6** SFC runs before DISM (:55-56); Microsoft's SFC guidance runs DISM
  `/RestoreHealth` first, so SFC repairs from a healthy store (Inferred, from
  memory of the "Use the System File Checker tool" article; not re-read this
  session). The task order is fixed by decision; flagged for Dinny.
- **C7** Under `-WhatIf`, `Test-NetConnection` prints
  `What if: Performing the operation "Invoke-CimMethod: QueryIsolationType"`
  (Verified, probe 2) but still returns a result. Cosmetic; set
  `$WhatIfPreference = $false` locally in `Test-OZOUpdateCatalog`.
- **C8** Under `-WhatIf`, module auto-loading prints "What if: Set Alias"
  lines (Verified, probe 2, for CimCmdlets and Dism). Cosmetic; known
  pitfall.
- **C9** `[Environment]::UserInteractive` (:80) is probably false in a WinRM
  session (wsmprovhost runs without a visible window station), so remote
  PowerShell is already refused (**Hypothesis**; check on the lab VM). Q2 is
  then about RDP and remote-control tools, where the session usually
  reconnects after the adapter returns.

## Proposed design

One file, same name, same `-Reboot`, same order. Plain functions as in the
model; no class.

| Function | Replaces | Notes |
|---|---|---|
| `Write-OZOLog` | `$this.ozoLogger.Write` | Creates the OZOLogger logger once (script scope) and writes; falls back to `Write-Warning` if it throws. Logging destinations unchanged. |
| `Test-OZOInteractiveSession` | :80 | Wraps `[Environment]::UserInteractive` so tests can mock it. |
| `Test-OZOWow64Process`, `Get-OZORelaunchArgument`, `Invoke-OZOProcess`, `Invoke-OZO64BitRelaunch` | :86-91 | Copied from the model; marker `OZO_WSD_RELAUNCHED`; switches `Reboot`, `WhatIf`, `Confirm`, `Verbose`, `Debug`. |
| `Get-OZOSystemPath` | `$Env:SystemRoot` | SF8. |
| `New-OZOTaskResult` | | `[PSCustomObject]@{ Task; Status = 'Succeeded'/'Skipped'/'Warning'/'Failed'; RestartNeeded = [Boolean] }`. |
| `Test-OZODiskFreeSpace` | `CheckDiskFreeSpace` | MF6, SF11. Low space is `Warning`, not `Failed`. |
| `Invoke-OZOSystemFileCheck` | `SFCScanNow` | SF2, MF3. |
| `Repair-OZOWindowsImage` | `DismRestoreHealth` | SF3, MF3. |
| `Clear-OZODnsCache` | `FlushDNS` | Already honours `-WhatIf`. |
| `Reset-OZONetworkAdapter`, `Wait-OZONetworkAdapter` | `CycleNICs` | MF5, SF7. |
| `Update-OZOGroupPolicy` | `RefreshGroupPolicy` | SF1, SF2; not domain-joined is `Skipped`. |
| `Test-OZOUpdateCatalog`, `Install-OZOWindowsUpdate` | `WindowsUpdates` | MF4, SF4. |
| `Get-OZORegistryValue`, `Test-OZOPendingReboot` | `CheckPendingReboot` | SF5, SF6; returns `Pending` and `Signals`. |
| `Restart-OZOComputer` | `RebootComputer` | SF12. |
| `Invoke-OZOSupportDoctor -Reboot` | the constructor | Validates, runs the tasks in the fixed order, each in its own `Try` (MF6), collects results, returns the exit code. |

All verbs are approved (`Get-Verb`). Every task function sends its commands'
output to `$null` and returns exactly one result object, so nothing leaks
into the exit code.

**How tests will mock.** Model layout: `Tests/Unit/{File,Functions,Script,ExitCode}.Tests.ps1`,
`Tests/Support/OZOTestSupport.ps1`, `Tests/Invoke-UnitTests.ps1` (copied:
refuses elevation and PowerShell 7, exit codes as the model's),
`Tests/Integration/` (lab VM only).

- Function tests load the functions from the real file by AST
  (`Get-OZOFunctionScriptBlock`), so `#Requires` (elevation, modules) never
  applies and nothing needs elevation. Every command that reads or changes
  the machine is mocked: `Get-CimInstance`, `Invoke-CimMethod`,
  `Get-NetAdapter`, `Disable-NetAdapter`, `Enable-NetAdapter`,
  `Clear-DnsClientCache`, `Repair-WindowsImage`, `Test-NetConnection`,
  `Get-Item` (via `Get-OZORegistryValue`), `Test-Path`, `Restart-Computer`,
  `Invoke-OZOProcess`, `New-OZOLogger`/`Write-OZOLog`.
- PSWindowsUpdate: a stub module in `Tests/Fixtures/Modules/PSWindowsUpdate/`
  exporting `Get-WindowsUpdate` and `Install-WindowsUpdate` with the
  parameters the script uses and bodies that throw (fail closed), imported
  before mocking (Pester needs the command to exist). A guard test AST-scans
  the script and fails if it calls a PSWindowsUpdate command the stub doesn't
  export (pitfall: a stub fails closed only for what it defines). Whether
  the real commands are aliases of one cmdlet is a Hypothesis that doesn't
  affect the stub.
- Whole-script and exit-code tests: a sandbox copy without line 1, run with
  `&` (Script.Tests) or `powershell.exe -File` (ExitCode.Tests), with the
  model's inserted stub block before `# MAIN` replacing every task's
  system commands, and `PSModulePath` pointing at the fixture modules
  (OZOLogger and PSWindowsUpdate stubs). A canary test proves the stubs are
  reached.
- W64 tests: real runs from SysWOW64's `powershell.exe`, as the model's
  W64a-c.

**Exit codes** (precedence 1, then 3010, then 0):

| Code | When |
|---|---|
| 1 | Refused (non-interactive, relaunch impossible, loop guard); any task `Failed`; restart requested but failed; unexpected error. A failed relaunch child's own code is passed through. |
| 3010 | No failure, no `-Reboot`, and a reboot is pending (registry signals, DISM `RestartNeeded`, update results). Only if Q1 is accepted. |
| 0 | Otherwise; also with `-Reboot` once the restart has been started, and with `-WhatIf`. |

Low disk space, not domain-joined and no pending updates don't fail the run.

## Questions for the consultant

Each changes what operators see; my recommendation follows each.

1. **Pending reboot: informational, or exit 3010?** Recommend **3010** when
   no task failed and `-Reboot` wasn't given; the log lines stay as they
   are. That's what the OZO convention is for, and interactive operators
   see no difference. Don't add "reboot only if pending" now; it could
   come later as an opt-in `-RebootIfPending` without breaking callers.
2. **Adapter cycling in remote sessions.** Recommend: keep cycling by
   default (backwards compatibility), with MF5 and SF7 fixed; restrict it to
   physical adapters (`Get-NetAdapter -Physical`, C3), since cycling Hyper-V
   and VPN adapters is never what a desktop repair wants, but ask the human
   because it changes what the script touches; log a Warning (no prompt)
   when `$env:SESSIONNAME` starts with `RDP-`. An opt-out switch such as
   `-SkipNetworkAdapterReset` is additive if the human wants one. Check C9
   on the lab VM first.
3. **`-WhatIf` and `ConfirmImpact`.** Recommend: every state-changing task
   honours `-WhatIf` (a fix, no change without the switch), and every task
   declares `ConfirmImpact = 'Medium'`. The plan said High for the reboot
   and adapter cycling; I withdraw that, because with the default
   `$ConfirmPreference` of High, High would **prompt on every run** where
   none prompts today. `-Confirm` then opts into a prompt per task.
4. **Exit 1 when a task fails** (today: always 0). Recommend yes, per the
   OZO convention; an unreachable update catalog counts as Failed, low disk
   space doesn't.
5. **The closing reboot recommendation (C5).** Recommend: show it only when
   a reboot is pending; otherwise log "No reboot needed." A log-text change
   only.
6. **Keep PSWindowsUpdate in `#Requires`?** Recommend keep (today a missing
   module refuses the whole run; moving it into the body would run the other
   tasks instead, a behaviour change), plus SF13's guard and lab check.
7. **gpupdate `/target:computer` (C2) and SFC-before-DISM order (C6).**
   Recommend no change in this cycle; ask Dinny, then decide.

## For Dinny

Endpoint practice questions, before Q2, Q7 and SF6 are settled:
- Is cycling network adapters worth doing at all in a desktop support run,
  and should it touch only physical adapters? Is the DHCP renew before the
  disable useful?
- DISM `/RestoreHealth` before SFC (C6)? `gpupdate /force` or
  `/target:computer /force` (C2)?
- Which pending-reboot signals to trust (SF6), and is 10% free space the
  right warning threshold?

## For Linny

Same pending-reboot question for Windows Server, if the script is used on
servers; and whether cycling `vEthernet` adapters on a Hyper-V host should
ever happen (C3).

## For PaulBlart

Elevated starts from `$Env:SystemRoot` paths (SF8); `Install-WindowsUpdate
-AcceptAll` scope (C4); PSWindowsUpdate as an unpinned third-party Gallery
module loaded elevated; the relaunch's `-ExecutionPolicy Bypass` (kept as in
the model).

## For Commela

M3: SF14 (help block: `.SYNOPSIS`, `.EXAMPLE`, `.OUTPUTS` with the exit codes,
`WhatIf`/`Confirm`; typos at :51 and :274), README task list (add the disk
and pending-reboot checks), screenshot alt text, and the OZO comment style
in the restructured functions.

## For Lawra

`.COPYRIGHT` in PSScriptInfo (:8) has no copyright holder or year and says
"version 2.0", not GPL-2.0-only; compare with the model's line. The README's
Sonic Healthcare thanks should be checked against
`knowledge/copyright-and-licensing.md`.
