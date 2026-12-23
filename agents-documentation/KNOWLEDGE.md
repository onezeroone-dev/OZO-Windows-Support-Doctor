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
  **1.1.1:** 198 tests (File 18, Functions 117, Script 63; 198 after Contesta's audit added IM13), all pass, exit 0,
  about 2 minutes. **Verified** 2026-12-16 (Pshelly, 5.1.26100.10248, Pester
  6.2.0). The suite needs the development OZO and OZOFiles modules cloned
  beside this repo (`..\OZO-PowerShell-Module`, `..\OZOFiles-PowerShell-Module`,
  on `development`); it fails loudly without them and never uses installed
  copies. Against v1.1.0 (`-ScriptPath`), only the six new XC tests fail.
  Before 1.1.1:
  189 tests (File 17, Functions 115, Script 57), all pass, exit 0, about
  2-3 minutes (Script.Tests starts about 60 child `powershell.exe` runs).
  **Verified** 2026-12-13 (Pshelly, 5.1.26100.9818, Pester 6.2.0), after
  IU9-IU11 for Contesta's final run (`reviews/contesta-final-2026-12-13.md`:
  IU9 kills F04, IU10 kills F05). IU6-IU8 came with the lab run's fix
  (183 after Contesta's second audit,
  `reviews/contesta-audit-2-2026-12-13.md`). Against the pre-fix script
  (`41b4c78`), IU6, IU7, IU8 and U3 fail (182 of 186 pass, checked before IU9-IU11 existed). The suite is 5.1 only; PowerShell 7 is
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
- No integration suite yet. The first real run (lab client, 2026-12-13) is
  under "Verified in the AD lab" below; what's still open is under "Not
  verified".

## Architecture and key facts

- Plain functions, no class (DECISIONS D5); `Set-StrictMode -Version Latest`;
  `#Requires -RunAsAdministrator` alone on line 1 (the tests' sandbox copy
  drops exactly that line), then `-Version 5.1`, `-PSEdition Desktop`,
  `-Modules` OZO (1.10.0), OZOFiles (1.3.0) and OZOLogger (unpinned).
  **Since 1.1.1** these come from the modules, not the script:
  Test-OZOWow64Process, Get-OZORelaunchArgument, Invoke-OZO64BitRelaunch,
  Invoke-OZOProcess, Test-OZOProcessScript, Get-OZOPropertyValue,
  Test-OZOModuleSignature, Get-OZOPendingReboot (OZO) and Get-OZOReparsePoint
  (OZOFiles, called with `-LiteralPath -Ancestors`). Test-OZORegistryKey,
  Get-OZORegistryValue and Get-OZOUpdateRebootRequired were removed (only the
  pending-reboot check used them). File.Tests F9 fails if the script defines
  a function either module exports (it would shadow the module's copy).
  The relaunch passes `-MessageAction` so its two lines are logged as they
  happen, before the child's events (W64a checks the order), and
  Test-OZOPendingReboot passes `-Verbose` on (a script's `-Verbose` doesn't
  reach module functions; PR8). PSWindowsUpdate is **not** in `#Requires`: a missing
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
  script treats `Failed` and `Aborted` as failures (Inferred mapping: no
  update failed in the lab).
- **`Get-WindowsUpdate` writes one object: a
  `System.Collections.ObjectModel.Collection[PSObject]` holding every update
  found**, not one object per update. `@(Get-WindowsUpdate).Count` is 1 with
  four updates pending, and that object's `KB` and `Title` don't exist, so
  1.1.0 before the fix logged "Found 1 pending Windows updates: ." (seen in
  the real run). The script now unrolls it with `| ForEach-Object { $_ }`.
  With no updates pending it writes nothing (`@(Get-WindowsUpdate).Count` is
  0); the script also handles an empty collection (IU7). **Verified**
  2026-12-13 in the AD lab (Pshelly).
  v1.0.0 wasn't affected: it only cast the result to `[Boolean]`.
- **`Install-WindowsUpdate` writes one `PSWindowsUpdate.WindowsUpdateJob`
  (a COM object) per update per stage**: KB5007651 alone came back three
  times, each with `X` = 3, `ChooseResult` Accepted, `DownloadResult`
  Downloaded, `InstallResult` Installed, `Result` Installed (String),
  `RebootRequired` False (Boolean), `KB`, `Title`, `Size`, `Status` `ADI----`.
  All three held the final state, so they're probably the same object
  written once per stage (Inferred). The script now keeps the last result per
  update (by KB and title), so a failure is logged once (IU8). **Verified**
  2026-12-13 in the AD lab (Pshelly), installed as SYSTEM from a scheduled
  task.
- `Get-WindowsUpdate` has a `-WhatIf` parameter; whether it honours it
  wasn't tested (the script turns WhatIf off for the search).
- The search works in a PowerShell Direct session as
  `CONTOSO\Administrator` (four updates found); installs were only run from
  scheduled tasks. **Verified** 2026-12-13.

## Test design

- **Since 1.1.1, the module seams.** Functions.Tests imports the dev OZO and
  OZOFiles modules; calls made inside a module are mocked with
  `-ModuleName OZO` (`Invoke-OZOProcess` for the relaunch,
  `Get-AuthenticodeSignature` for the signature check, and the private
  `Test-OZORegistryKeyPresent`, `Get-OZORegistryValueData`,
  `Get-OZOUpdateAgentRebootRequired` behind Get-OZOPendingReboot). In
  Script.Tests the child loads the real dev modules through `#Requires`, and
  the stub block replaces those four functions **in the OZO module's own
  scope** (`. (Get-Module OZO) { Function script:... }`), since a
  script-scope stub doesn't reach calls the module makes itself; the helpers
  they call are global. If OZO renames one, the stub prints `STUB GUARD` and
  exits 98 rather than read the real registry. The OZOLogger fixture carries
  the real module's GUID, because OZOFiles' `RequiredModules` names it.
- **XC3 (2026-12-16):** with the `SetShouldExit` line removed, a failure
  still exits 1 and a pending restart 3010 with the real OZO 1.10.0 and
  OZOFiles 1.3.0 loaded by `#Requires`, so these modules don't trigger the
  lost-exit-code bug either (M59 stays equivalent); the guard stays.
- XC1 reads the expected OZO and OZOFiles versions from the development
  manifests and the minimums from the script's own `#Requires`, so it needs
  no edit when either module is released; only a change to the script's
  `#Requires` changes what the refusal tests expect (Pshelly, 2026-12-22; the
  exact pins `OZO 1\.10\.0` and `OZOFiles 1\.3\.0` broke when OZO 1.11.0 and
  OZOFiles 1.4.0 were released).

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
  misleadingly. The eight `What if:` lines a run prints (four from RP2,
  one each from NA5, IU1, IU6 and RC3) can't be suppressed: `ShouldProcess` writes them straight to the host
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
    `#Requires -Modules PowerShellGet` itself gave 0. Kept as a guard.
    **The lab run didn't trigger it either** (2026-12-13, OZOLogger 1.2.1
    and the real PSWindowsUpdate 2.2.1.5): a copy without the
    `SetShouldExit` line exited 1 (refused, from PowerShell Direct) and 3010
    (`-WhatIf -SkipNetworkAdapterReset` with a pending restart, after a real
    update search), the same as the real script. So M59 is equivalent with
    today's modules; the guard is cheap and stays.
  - `Get-OZORegistryValue` H5 reads the real, read-only HKLM `CurrentBuild`
    (accepted, finding 13).
  - Test-OZOProcessScript is tested through its `-CommandLineArgument`
    parameter (H7); the default, `GetCommandLineArgs()`, is exercised by
    every Script.Tests run.

## Verified in the AD lab (2026-12-13, Pshelly)

Client `WIN-4AEOJJVTM8K` (Windows 11 Enterprise Evaluation 24H2, build
26100.1742 at the start, Windows PowerShell 5.1.26100.1591), joined to
`contoso.com`, as `CONTOSO\Administrator`. How to drive the client
interactively is in `~/Git/Orchestrator/claude/labs/ozo-ad-lab.md`
("Support Doctor lab run"). **Verified** unless marked.

- **Running interactively:** one-time autologon of `CONTOSO\Administrator`,
  then a scheduled task for that user with `-LogonType Interactive
  -RunLevel Highest`, which opens a visible elevated console in session 1.
  Runs 1 and 2 used a wrapper in that console that starts `powershell.exe
  -NoProfile -ExecutionPolicy Bypass -File <script>` (`UseShellExecute`
  false, same console) and records its exit code; runs 3 and 4 were typed at
  a `PS C:\Scripts>` prompt (keystrokes sent by a second elevated task). In such
  a task `[Environment]::UserInteractive` is True and `SESSIONNAME` is empty.
- **Install:** `Install-Module PSWindowsUpdate -RequiredVersion 2.2.1.5
  -Repository PSGallery -Scope AllUsers` (with `-Force`, because PSGallery is
  Untrusted on a fresh build and remoting can't answer the prompt; an
  operator gets the prompt) put it in
  `C:\Program Files\WindowsPowerShell\Modules\PSWindowsUpdate\2.2.1.5`.
  `Install-Module OZOLogger -Repository PSGallery -Scope AllUsers -Force`
  kept OZOLogger 1.2.1 (the lab build had installed it; the Gallery's
  newest). The four code files pass `Test-OZOModuleSignature` (Valid,
  timestamped, thumbprint `44F9A4D2...785BC3`), and
  `Import-OZOPSWindowsUpdate` returns Imported True and imports that copy by
  path (functions loaded from the script, child `powershell.exe`).
- **`[Environment]::UserInteractive` is False in a PowerShell Direct
  session** and in its child `powershell.exe` (C9): the script refuses there
  (event "Please run this script in an interactive session.", exit 1). WinRM
  wasn't tried; it uses the same remoting host as PowerShell Direct
  (Inferred to behave the same).
- **Run 1** (pre-fix script `41b4c78`, no switches, 47 minutes): disk
  Succeeded (102.58 GB of 126.85 GB free); DISM RestoreHealth Succeeded (13.5
  minutes); SFC Succeeded; DNS flush Succeeded; one physical adapter
  (`Ethernet`, Hyper-V) renewed, disabled and re-enabled, Succeeded; Group
  Policy Succeeded (11 s, no log-off prompt); Windows updates logged "Found 1
  pending Windows updates: ." (the bug above; four were pending), installed
  all four (Security platform, MSRT, Defender intelligence, 2026-09
  cumulative update; 30 minutes) and Succeeded; pending reboot: CBS and
  Windows Update (`PendingFileRenameOperations` logged as Information).
  **Exit code 3010.**
- **SFC after a real repair exits 0 (D6 settled).** Before run 1,
  `C:\Windows\System32\calc.exe` was altered (16 bytes appended after
  `takeown` and `icacls`). In run 1, CBS.log shows "Hashes for file member
  'calc.exe' do not match", "Repairing file ... calc.exe from store" and
  "Repair complete", the file's hash is back to the original, and the task
  logged "Repaired Windows (SFC).", so `sfc.exe /scannow` exited 0: no false
  exit 1. Also, `sfc /verifyfile=<file>` exits 0 both for a clean file and
  for one with a violation, so SFC's exit code doesn't report what it found.
  Whether `/scannow` exits non-zero when it *can't* repair is unknown
  (Hypothesis: also 0, so the SFC task's failure branch would be rare).
- **Run 2** (`-WhatIf -SkipNetworkAdapterReset`, restart pending): pre-fix
  script, the M59 copy and the fixed script all exited **3010**, with no
  DISM, SFC, flush, gpupdate or install. The fixed script logged "Found 3
  pending Windows updates: KB4052623 ...; KB5007651 ...; KB5129195 ...".
- **Run 3** (fixed script, typed at the prompt): every task Succeeded; it
  found and installed 4 updates (Defender platform, Security platform, the
  2026-12 .NET Framework and cumulative updates), named in the log, so the
  fixed search and result handling ran for real ("Installed Windows
  updates."); DISM took
  20 minutes after the cumulative update; pending reboot CBS and Windows
  Update; exit 3010 (Inferred from the log: the console session locked before
  the exit code was read).
- **Restarts:** the cumulative updates restarted the client twice; the
  pending-reboot signals were gone afterwards.
- **Run 4** (fixed script, typed at the prompt after the restarts; the
  README screenshot): every task Succeeded, "Found no pending Windows
  updates.", "No pending reboot detected." (with
  `PendingFileRenameOperations` logged as Information only), DISM 14
  minutes, SFC 3 minutes; `$LASTEXITCODE` typed afterwards showed **0**.
  Typed at the prompt, the script isn't the process's `-File` target, so
  `SetShouldExit` isn't called and `exit 0` sets `$LASTEXITCODE` as usual.
- **Exit codes seen for real:** 1 (refused under PowerShell Direct), 3010
  (runs 1 and 2), 0 (run 4).

## Not verified (lab client VM, when the human asks)

- `gpupdate /force` stopping at a log-off prompt with a shared console (C2).
  **Inferred**; it didn't prompt in the lab.
- `sfc /scannow`'s exit code when it finds a violation it can't repair.
  **Hypothesis** (above).
- An update whose `Result` is `Failed` or `Aborted` (none failed in the lab).
  **Inferred** mapping.
- Whether `Get-WindowsUpdate` honours `-WhatIf` (the script doesn't rely on
  it).
- A Remote Desktop session (`SESSIONNAME` `RDP-*`) skipping the adapter reset;
  RDP from Claude's shell doesn't work in the lab.
