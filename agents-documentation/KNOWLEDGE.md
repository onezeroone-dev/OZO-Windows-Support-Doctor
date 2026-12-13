# Knowledge

Labels: **Verified** (observed or tested, with evidence) · **Inferred**
(reasoned, not tested) · **Hypothesis** (to be tested)

General PowerShell and Pester traps are in
`~/Git/Orchestrator/claude/knowledge/powershell-pitfalls.md`; this file keeps
only what's specific to this script.

## Environment and commands

- **Unit tests** (Windows PowerShell 5.1, Pester 5.5+, unelevated; the runner
  refuses elevation and PowerShell 7), from the repo root:
  `powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1`.
  From an agent's Bash tool:
  `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`.
  183 tests (File 17, Functions 109, Script 57), all pass, exit 0, about
  3-4 minutes (Script.Tests starts about 60 child `powershell.exe` runs).
  **Verified** 2026-12-13 (Pshelly, 5.1.26100.9818, Pester 6.2.0), after
  Contesta's second audit (`reviews/contesta-audit-2-2026-12-13.md`). The suite is 5.1 only; PowerShell 7 is
  covered only by F2 (the script parses there) and the lint run.
- **Mutants** (Contesta's driver and IDs, `%TEMP%\contesta-wsd\tools\`;
  Pshelly's re-check 2026-12-12 ran each mutant in its own repo copy and
  child `powershell.exe`): M18, M24-M26, M28, M29, M51, M55, M58, M60,
  M62, M64-M72 and new P1-P8 (R2-L1 location, link and fail-closed paths,
  import by path, the domain-query failure, DISM Failed with a restart, the
  signal list's separator) all killed; only M59 survives (see "Known gaps"
  under Test design). **Verified** 2026-12-13. After Contesta's second
  audit (Pshelly, 2026-12-13, Functions.Tests in a repo copy and child
  `powershell.exe` per mutant, `%TEMP%\pshelly-wsd3\`): C14 (no "not
  installed" branch) killed by IM2, C12 (stop at the first link) by LK5, C2
  (skip a missing folder) still by LK4, and with Get-OZOReparsePoint removed
  LK4 fails too (it used to pass); M00 109/109.
- **Old-code check:** `-ScriptPath <copy>` runs only `Script.Tests.ps1`
  against another version. Against v1.0.0
  (`git show v1.0.0:ozo-windows-support-doctor.ps1`) and the pre-fix
  development script (`da80f7c`): 47 of 48 fail, runner exit 47; the one
  that passes is E13 (`-Reboot` with a pending restart restarts and exits 0,
  which the old script also did). **Verified** 2026-12-12. With the 57
  Script tests of 2026-12-13: v1.0.0 fails 56 of 57, runner exit 56, E13
  still the one pass. **Verified** 2026-12-13 (Pshelly).
- **Lint:** `Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1`
  (Error and Warning): 0 findings on 5.1 and on pwsh 7.6.11, PSScriptAnalyzer
  1.25.0. **Verified** 2026-12-12.
- No integration suite yet. Lab-only checks are listed under "Not verified"
  below.

## Architecture and key facts

- Plain functions, no class (DECISIONS D5); `Set-StrictMode -Version Latest`;
  `#Requires -RunAsAdministrator` alone on line 1 (the tests' sandbox copy
  drops exactly that line), then `-Version 5.1`, `-PSEdition Desktop`,
  `-Modules OZOLogger`. PSWindowsUpdate is **not** in `#Requires`: a missing
  or unsigned module fails only the update task. **Verified**: File.Tests F3.
- Main block: `Test-OZOWow64Process` → `Invoke-OZO64BitRelaunch` (marker
  `OZO_WSD_RELAUNCHED`, passes `Reboot`, `SkipNetworkAdapterReset`, `WhatIf`,
  `Confirm`, `Verbose`, `Debug`) or `Invoke-OZOSupportDoctor`; then
  `$Host.SetShouldExit($ExitCode)` when this process was started to run this
  script (`Test-OZOProcessScript`), then `exit`. **Verified**: Script.Tests
  R1-R5, W64a-c.
- `Invoke-OZOSupportDoctor` refuses a non-interactive session (exit 1, no
  task, no restart), then runs, each in its own `Try`: `Test-OZODiskFreeSpace`,
  `Repair-OZOWindowsImage` (DISM, `-NoRestart`), `Invoke-OZOSystemFileCheck`
  (SFC), `Clear-OZODnsCache`, `Reset-OZONetworkAdapter`,
  `Update-OZOGroupPolicy`, `Install-OZOWindowsUpdate`, `Test-OZOPendingReboot`.
  Each returns one `New-OZOTaskResult` (`Task`, `Status` Succeeded, Skipped,
  Warning or Failed, `RestartNeeded`, `Signals`). Exit code: 1 if any Failed
  or the restart failed; else 3010 if any `RestartNeeded` and no `-Reboot`
  (also under `-WhatIf`); else 0. `-Reboot` restarts even after a failed
  task. **Verified**: Script.Tests E1-E15, Functions ID1-ID6.
- Restart signals counted: CBS `RebootPending` key, the Windows Update Agent's
  `Microsoft.Update.SystemInfo.RebootRequired` (falling back to the
  `WindowsUpdate\Auto Update\RebootRequired` key when the COM call throws), a
  pending computer rename, DISM's `RestartNeeded`, and an installed update's
  `RebootRequired`. `PendingFileRenameOperations` is logged as Information
  only. **Verified** (logic): Script.Tests E5-E10, U5.
- Disk thresholds: system drive (from `[Environment]::SystemDirectory`) under
  20 GB or 10% free, other fixed drives under 5 GB or 10%: Warning, never a
  failure; a drive with no size is skipped with a Warning; a failed CIM query
  is a Warning. **Verified**: Script.Tests D1-D4, Functions DF1.
- Network: `Get-NetAdapter -Physical` with `Status -eq 'Up'`; skipped with a
  Warning when `$env:SESSIONNAME` starts `RDP-`, or with Information under
  `-SkipNetworkAdapterReset`. Per adapter: DHCP renewal through
  `Win32_NetworkAdapterConfiguration` filtered by `InterfaceIndex` (a non-zero
  `ReturnValue` is only a Warning), disable, enable (retried once, then an
  Error with recovery instructions and Failed), then wait up to 60 s for
  `Up` (Warning if not). **Verified**: Script.Tests N1-N9.
- PSWindowsUpdate: `Import-OZOPSWindowsUpdate` takes version 2.2.1.5 from
  `Get-Module -ListAvailable`, but only the copy whose `ModuleBase` is
  `<GetFolderPath(ProgramFiles)>\WindowsPowerShell\Modules\PSWindowsUpdate\2.2.1.5`
  (`Get-OZOAllUsersModulePath`; admin-only, so no swap between check and
  import, D7 R2-L1); a copy elsewhere only (such as Documents) fails the
  update task with the all-users install command. Then: that folder and every
  parent must not be a reparse point (`Get-OZOReparsePoint`, which throws for
  a missing folder: fail closed); every code file (`.dll .psd1 .psm1 .ps1xml
  .ps1 .cdxml .cat .exe`, recursive, hidden included) is Authenticode Valid,
  timestamped and signed by `44F9A4D2BB68267E25C23A70F7DE78C112785BC3`; the
  four shipped code files exist; nothing inside is a link; then it imports
  that `.psd1` by path with `$WhatIfPreference = $false`. Any step that throws
  returns Imported false (fail closed). **Verified** (logic): Functions
  MS1-MS5, LK1-LK4, IM1-IM12. `GetFolderPath(ProgramFiles)` ignores a changed
  `$env:ProgramFiles` (IM12, **Verified** 2026-12-12 on 5.1). In a 32-bit
  process it would return Program Files (x86), but the script relaunches in
  64-bit first.
- Executables come from `[Environment]::SystemDirectory` (`sfc.exe`,
  `gpupdate.exe`) and `GetFolderPath('Windows')\Sysnative` (relaunch), never
  from `$env:SystemRoot`. **Verified**: File.Tests G2, Functions H3, RP3.

## Facts about PSWindowsUpdate 2.2.1.5

From `Save-Module` into an empty temp folder, never imported, folder deleted
(Pshelly, 2026-12-12). **Verified**:
- Files: `PSWindowsUpdate.dll`, `.psd1`, `.psm1`, `.Format.ps1xml` (each
  Authenticode Valid, signer thumbprint `44F9A4D2...785BC3`, timestamped),
  plus unsigned `PSWindowsUpdate.dll-Help.xml`, `PSWindowsUpdate.xml`,
  `PSGetModuleInfo.xml` and `PSWUSettings.xml.tmp`.
- The manifest: `RootModule` the DLL, `NestedModules` the `.psm1`,
  `CompatiblePSEditions = Desktop`, `CmdletsToExport` includes
  `Get-WindowsUpdate` (not `Install-WindowsUpdate`).
- The `.psm1` runs `Get-ChildItem -Path $PSScriptRoot | Unblock-File` on
  import, and defines `Install-WindowsUpdate` (and `Download-`, `Hide-`,
  `Show-WindowsUpdate`, `Get-WUList`, `Get-WUInstall`) as **aliases** of
  `Get-WindowsUpdate`. The DLL contains the string `InvocationName`, so the
  cmdlet probably decides to install from the name it was called by
  (Inferred).
- The DLL contains the strings `Result`, `RebootRequired`, `Installed`,
  `Failed`, `Downloaded`, `Accepted`, `Aborted`, `InstalledWithErrors`. The
  script treats `Failed` and `Aborted` as failures (Inferred mapping; the
  object shape is a Hypothesis until the lab run).

## Test design

- `Tests/Unit/File.Tests.ps1`: static AST checks (requirements, version,
  strict mode, encoding, help, no WMI, no `$env:SystemRoot`, no
  `Start-Process`, every state-changing command after `ShouldProcess` in a
  `SupportsShouldProcess` function, `ConfirmImpact` Medium, PSWindowsUpdate
  stand-in exports everything the script calls, pin and thumbprint).
- `Tests/Unit/Functions.Tests.ps1`: functions loaded by AST, strict mode,
  fail-closed mocks for every state-changing command in the outer
  `BeforeAll`; `Invoke-CimMethod` mocks need `-RemoveParameterType InputObject`
  because its `InputObject` is typed `CimInstance`. MS4 and LK1-LK5 build
  junctions under TestDrive (`%TEMP%`); its `BeforeAll` runs the real
  Get-OZOReparsePoint on the TestDrive root and, if `%TEMP%` is reached
  through a link or junction, they skip with the reason rather than fail
  misleadingly. The seven `What if:` lines a run prints (RP2, NA5, IU1,
  RC3) can't be suppressed: `ShouldProcess` writes them straight to the host
  UI, past every redirection including `*>$null` (checked on 5.1); RC3 sets
  a stand-in `$env:COMPUTERNAME` so the record doesn't name the real host.
- `Tests/Unit/Script.Tests.ps1`: real `powershell.exe -File` runs of a sandbox
  copy with the stub block from `Tests/Support/OZOTestSupport.ps1` inserted
  before `# MAIN` (or before `# Create a Main object` in v1.0.0). The fake
  machine is JSON in `$env:OZO_FAKE`, kept in the AppDomain so that stub
  functions called from v1.0.0's class methods share one state. Stubs print
  `CALL ...`; the stand-in logger prints `LOG <Level>: <Message>`.
  `PSModulePath` for the child is the fixture modules plus
  `System32\WindowsPowerShell\v1.0\Modules` only.
- Harness limits against v1.0.0 (documented so its failure count is read
  right): its `[System.Management.Automation.ManagementBaseObject]` cast fails
  on a fake configuration that matches by `Index`, so N4 fails there by a
  cast error rather than a wrong renewal; its interactive check reads
  `[Environment]::UserInteractive` directly, which a stub can't change, so M1
  fails there because it runs the tasks. The v1.0.0 relaunch stub drops
  `-WindowStyle Hidden`, which would hide the console the child shares.
  **R1-R5 fail on v1.0.0 only because of the harness:** v1.0.0 checks for a
  32-bit process inline, not in a function, so the stub
  (`Test-OZOWow64Process`, driven by the fake's `Wow64`) can't fake it and the
  old script runs the tasks in a 64-bit test process. Those failures say
  nothing about v1.0.0's relaunch; W64a-c (real runs from SysWOW64's
  `powershell.exe`) cover its defects for real (Contesta's audit, 2026-12-12).
- Known gaps the harness can't close (Contesta's audit, 2026-12-12):
  - `$Host.SetShouldExit` (main block, mutant M59) survives: the stand-in
    OZOLogger doesn't trigger the lost-exit-code bug it guards against.
    Tried 2026-12-12 (Pshelly, 5.1): a `#Requires` module that calls a
    function or a script block while loading, or whose manifest has
    `RequiredModules = 'PowerShellGet'`, still exits 3; only
    `#Requires -Modules PowerShellGet` itself gave 0. Kept as a guard; the
    lab run is where it would show.
  - `Get-OZORegistryValue` H5 reads the real, read-only HKLM `CurrentBuild`
    (accepted, finding 13).
  - Test-OZOProcessScript is tested through its `-CommandLineArgument`
    parameter (H7); the default, `GetCommandLineArgs()`, is exercised by
    every Script.Tests run.

## Not verified (lab client VM, when the human asks)

- `sfc.exe` exit codes after a successful repair (the script fails the task
  on any non-zero code). **Hypothesis**.
- `Install-WindowsUpdate` result objects (`Result`, `RebootRequired`) and
  whether `Get-WindowsUpdate` honours `-WhatIf` (the script doesn't rely on
  it). **Hypothesis**.
- `[Environment]::UserInteractive` in a WinRM session (C9). **Hypothesis**.
- `gpupdate /force` stopping at a log-off prompt with a shared console (C2).
  **Inferred**.
- The real module passing `Test-OZOModuleSignature` after `Install-Module`
  (the Gallery package passed `Get-AuthenticodeSignature`, as above).
