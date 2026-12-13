# Security review 2: OZO Windows Support Doctor 1.1.0 (2026-12-12)

Reviewer: PaulBlart. Branch `development` at `3c3e3e3`, script 1.1.0
(Pshelly's rewrite). Second read after the fixes for
`security-review-2026-12-12.md` (M1, L1-L4), against DECISIONS D5 and D6.
Read-only: no code changed by this review.

Labels: **Verified** (observed or tested here, with evidence) ·
**Inferred** (reasoned, not tested) · **From memory** (not re-checked
against the source today).

## Summary

**No critical or high findings.** M1's purpose is met: a malicious new
PSWindowsUpdate release on the Gallery can no longer reach the elevated
path. What's left needs code already running as the account that elevates,
which is the L2 premise, so everything new is Low or Informational.

| ID | Severity | Status | Location | Finding |
|---|---|---|---|---|
| M1 | Medium | **Fixed** for PSWindowsUpdate; OZOLogger part left by D6 (see R2-L2) | `ozo-windows-support-doctor.ps1:886-1012` | Pin, signer-thumbprint and timestamp check, import by path |
| L1 | Low | **Left** (D5, for the human to review) | `:1072` | `-AcceptAll` still includes drivers and optional updates |
| L2 | Low | **Partly fixed**; rest open (see R2-L3) | `:295`, `:329`, `:343`, `README.md:21`, `:29` | API paths done; README scopes and module path remain |
| L3 | Low | **Fixed** | `:498`, `:548`, `:588`, `:716`, `:830`, `:1066`, `:1188` | `ShouldProcess` around every state-changing task |
| L4 | Low | **Open**, not in D5 or D6 | repository | Still no `SECURITY.md` |
| R2-L1 | Low | New | `:976`, `:989`, `:1004` | The checked copy can be in a folder the unelevated user can write, and is checked then re-read |
| R2-L2 | Low | New (residual of M1) | `:4`, `README.md:21` | OZOLogger loaded elevated with no pin or check |
| R2-L3 | Low | New (residual of L2) | `README.md:21`, `:29`; `:504`, `:594`, `:695`, `:875` | README installs OZOLogger and the script to the user's scope; inbox modules autoload through PSModulePath |
| R2-I1 | Info | New | `:976` | A failing user-scope copy blocks the update task instead of falling back |
| R2-I2 | Info | New | PSWindowsUpdate `.psm1` line 1 | Module's elevated `Unblock-File` over its own folder |
| R2-I3 | Info | New | `:281`, `:298` | Relaunch marker can be planted: denial of service only |
| R2-I4 | Info | Checked, fine | `:186-316` | Relaunch |

## Verdicts on the first review's findings

### M1: fixed for PSWindowsUpdate

- `Import-OZOPSWindowsUpdate` (`:954-1012`): exact version 2.2.1.5
  (`:976`); every code file under the version folder checked by
  `Test-OZOModuleSignature` (`:886-951`): Authenticode `Valid`, signer
  thumbprint `44F9A4D2BB68267E25C23A70F7DE78C112785BC3`, timestamp present;
  links and junctions inside the folder fail; the four expected files must
  exist; then `Import-Module` by the full path of the checked
  `PSWindowsUpdate.psd1` (`:1004`), so it imports the copy it checked, not
  whatever PSModulePath resolves later. Failure fails only the update task
  (exit 1), per D5.
- The timestamp requirement matters: the publisher's certificate expired
  2025-04-13, so without a timestamp `Valid` wouldn't hold anyway; with it,
  a signature made after expiry can't pass.
- **Can an unsigned extra file run code on import?** No, as far as I can
  establish (**Inferred**, from the package contents, **Verified** below):
  - The manifest (`PSWindowsUpdate.psd1`, signed) names `RootModule =
    'PSWindowsUpdate.dll'`, `NestedModules = 'PSWindowsUpdate.psm1'`,
    `FormatsToProcess = 'PSWindowsUpdate.Format.ps1xml'`; no
    `ScriptsToProcess`, `TypesToProcess`, `RequiredAssemblies` or
    `RequiredModules`. Everything PowerShell loads is named there and is in
    the checked set.
  - The `.psm1` does only `Get-ChildItem -Path $PSScriptRoot |
    Unblock-File`, nine `New-Alias` calls and `Export-ModuleMember`. It
    loads nothing.
  - `PSWindowsUpdate.dll` references only strong-named framework and
    PowerShell assemblies (mscorlib, System, System.Core, System.Web,
    System.Management, System.ServiceProcess, Microsoft.CSharp,
    System.Management.Automation, Microsoft.Management.Infrastructure), so
    there's no local dependency to plant; a planted `.dll` or `.exe` would
    fail the check anyway, including satellite folders (`-Recurse`).
  - The package also ships `PSWindowsUpdate.xml` (XML doc comments),
    `PSWindowsUpdate.dll-Help.xml` (help), `PSWUSettings.xml.tmp` (CLIXML
    SMTP settings template) and `PSGetModuleInfo.xml`. None is code. The DLL
    reads PSWUSettings only for `-SendReport` (**Inferred** from strings;
    the script doesn't use it). I didn't decompile the DLL.
- **Tests exist:** `Tests/Unit/Functions.Tests.ps1:295-382` (wrong signer,
  unsigned, no timestamp, hash mismatch, planted `.ps1`, missing file,
  wrong version, failed check not imported). Contesta is auditing the
  suite; I didn't run it.

### L1: left by D5

Unchanged at `:1072`, logged per update (`:1064`). D5 leaves the default
for the human, which is the right owner. Still Low. Nothing more from me.

### L2: partly fixed

- Fixed: `sfc.exe` and `gpupdate.exe` through `[Environment]::SystemDirectory`
  (`:329`, `:554`, `:836`), the system drive from the same (`:343`),
  Sysnative from `GetFolderPath(Windows)` (`:295`): none read the process
  environment now. PSWindowsUpdate installs with `-Scope AllUsers`
  (`README.md:22`).
- Open: see R2-L3 (README lines 21 and 29, inbox module autoload) and R2-L2
  (OZOLogger).

### L3: fixed

Every state-changing task calls `ShouldProcess` first, `ConfirmImpact`
Medium. Read-only steps run under `-WhatIf` by design (catalog probe `:872`,
update search `:1048`). One side effect under `-WhatIf`: importing
PSWindowsUpdate still runs its `Unblock-File` (`:1001`), which removes
Zone.Identifier streams in its own folder. Harmless; noted only so nobody is
surprised.

### L4: open

No `SECURITY.md` (`git ls-files`, Verified). Not in D5's scope and not
mentioned in D6, so it wasn't consciously left, just not picked up.
Public repo. Cheap: the house `SECURITY.md`.

## New findings

### R2-L1 (Low): the checked copy can sit in a folder the unelevated user can write, and is re-read after the check

- **Where:** `:976` takes the first 2.2.1.5 that `Get-Module
  -ListAvailable` returns; `:989` checks it; `:1004` imports it.
- **Weakness:** CWE-367 (TOCTOU race), CWE-427 (Uncontrolled Search Path
  Element).
- **Evidence (Verified):** on this workstation Windows PowerShell 5.1's
  PSModulePath starts with `C:\Users\<name>\OneDrive\Documents\WindowsPowerShell\Modules`,
  then `C:\Program Files\WindowsPowerShell\Modules`. With two identical
  copies on a scratch PSModulePath (user folder first), the script's exact
  lookup expression returned the user-folder copy. So a copy in the
  elevating account's Documents is preferred over the AllUsers copy the
  README tells technicians to install.
- **Attack path:** code running unelevated as the technician's account
  places a genuine, validly signed 2.2.1.5 in Documents (it passes the
  check), then swaps `PSWindowsUpdate.dll` or `.psm1` for its own after
  `Get-AuthenticodeSignature` reads it and before `Import-Module` reads it
  again. An opportunistic lock on the file makes that race reliable rather
  than lucky (**Inferred**, the standard TOCTOU technique; not
  demonstrated). The same works by retargeting a junction at the version
  folder itself: `Test-OZOModuleSignature` checks reparse points inside the
  folder (`:914`) but not `ModuleBase` itself or its parents. A variant
  without the race: mixing genuine files from an older release signed with
  the same certificate (**Inferred**; I didn't check which older versions
  share the thumbprint). That runs only the publisher's code, so it's minor.
- **Why Low:** the attacker needs code running as the account that elevates,
  which can already plant a `profile.ps1`, a user `PSModulePath`, or a
  shadowing module (L2, R2-L3). It adds no new capability; it just means
  the signature check doesn't protect against that attacker. A standard user
  can't reach a separate admin account's Documents. OneDrive sync widens
  who can *deliver* a file there, but the check stops unsigned files and the
  race still needs local code.
- **Fix direction (Pshelly), low friction:** accept the module only when
  its `ModuleBase` is under
  `[Environment]::GetFolderPath('ProgramFiles')\WindowsPowerShell\Modules`
  (which only administrators can write) and `ModuleBase` itself isn't a
  reparse point; otherwise fail the update task with the existing
  AllUsers install command (`:973`). That matches the README, closes the
  race, the junction and R2-I1/R2-I2, and costs technicians nothing beyond
  the install line they were already given. Optional, only if a user-scope
  copy must stay allowed: pin the four files' SHA256 hashes and copy them to
  an admin-only temporary folder before checking and importing the copy.
- **Test:** with `Get-Module -ListAvailable` mocked to return a 2.2.1.5
  whose `ModuleBase` is outside Program Files, `Imported` is false and
  `Import-Module` isn't called; with a Program Files `ModuleBase`, it
  proceeds. Fails on today's code.

### R2-L2 (Low): OZOLogger unpinned (residual of M1)

- **Where:** `:4` `#Requires -Modules OZOLogger`; `README.md:21`
  `Install-Module OZOLogger` (no version, repository or scope).
- **Status:** D6 keeps it unpinned ("the human's own signed module"). M1 is
  Medium, below the bar where only the human can set it aside, so I accept
  the consultant's call, but D6 is marked "for the human to review" and this
  should be part of that review.
- **Why Low now:** the same PowerShell Gallery account publishes this
  script, so a stolen key could ship a malicious script as easily as a
  malicious OZOLogger; pinning OZOLogger inside the script protects only
  technicians who update the module but not the script. Note it's
  inconsistent with the sibling OZO Windows Event Log Provider Setup, which
  pins OZOLogger by hash (its D11).
- **Fix direction:** none required now. If the human wants consistency,
  the sibling's D11 pattern. The scope part is in R2-L3.

### R2-L3 (Low): what's left of L2

- `README.md:21` `Install-Module OZOLogger` and `:29` `Install-Script
  ozo-windows-support-doctor` don't say `-Scope AllUsers`. Under
  PowerShellGet 2.x the default from an elevated session is AllUsers but
  from a normal one is CurrentUser (**From memory**, the Install-Module
  docs), so a technician can end up with the script or OZOLogger in their
  Documents, writable unelevated. README-only fix: add `-Scope AllUsers`
  (and `-Repository PSGallery`) to both lines (Pshelly or Commela).
- Inbox cmdlets autoload through PSModulePath (`Repair-WindowsImage` `:504`,
  `Clear-DnsClientCache` `:594`, `Get-NetAdapter` `:695`,
  `Test-NetConnection` `:875`), and the user's Documents comes first. Same
  premise and rating as L2. A fix would import those modules by their
  System32 path; I don't think it's worth the code for this premise.

### Informational

- **R2-I1:** if the user-scope 2.2.1.5 fails the check, the update task
  fails rather than trying the AllUsers copy (`:976` takes only the first).
  Denial of service by the same-account attacker; R2-L1's fix removes it.
- **R2-I2:** PSWindowsUpdate's `.psm1` runs `Get-ChildItem $PSScriptRoot |
  Unblock-File` elevated (Verified in the package). In a user-writable
  folder a hard link (not a reparse point, and with a non-code extension not
  checked) would point that at another file and strip its
  Mark-of-the-Web. Negligible impact; closed by R2-L1's fix.
- **R2-I3:** `OZO_WSD_RELAUNCHED=1` set in the user's environment
  (`HKCU\Environment`) makes a 32-bit run refuse with exit 1 (`:281`).
  Denial of service only, same-account premise. No fix needed.
- **R2-I4, relaunch (`:186-316`), fine:** `-NoProfile` (the child doesn't
  load the user's profile), Sysnative path from the Windows API, script path
  quoted (Windows forbids `"` in paths) and only fixed switch names
  appended, so nothing operator- or attacker-controlled reaches the command
  line; `-ExecutionPolicy Bypass` is not a boundary; `UseShellExecute =
  $false` with a full path, so no search path; the marker is process-scope
  and removed in `Finally`. The child inherits the environment (including
  any user-set PSModulePath), which is the L2 premise again. Tests:
  `Tests/Unit/Script.Tests.ps1:284-317`, `Functions.Tests.ps1:125-154`.

## What I read, ran and couldn't check

- **Read in full:** `ozo-windows-support-doctor.ps1` (1,349 lines), my
  first review, DECISIONS D5 and D6, README prerequisites and installation.
  **Sampled:** the security-relevant tests (by grep).
- **Ran:**
  - `git pull --rebase`: HEAD `3c3e3e3`.
  - `Save-Module PSWindowsUpdate -RequiredVersion 2.2.1.5 -Repository
    PSGallery` into a new empty temp folder (never imported): file list,
    manifest and `.psm1` read; DLL references with
    `ReflectionOnlyLoadFrom` in Windows PowerShell 5.1; DLL user strings
    searched. Folder deleted afterwards.
  - PSModulePath order in `powershell.exe -NoProfile`; the script's lookup
    expression against two scratch copies (user folder first): picked the
    user-folder copy. Exit 0.
  - `Invoke-ScriptAnalyzer` 1.25.0 with the repo's
    `PSScriptAnalyzerSettings.psd1`: no findings.
- **Not done:** the unit suite (Contesta's run, in progress); a TOCTOU
  demonstration (not needed to establish a Low); decompiling
  `PSWindowsUpdate.dll`; checking which older PSWindowsUpdate releases
  share the certificate. gitleaks, osv-scanner and Semgrep aren't
  installed.

## Decisions for the human

1. **R2-L1:** accept PSWindowsUpdate only from the AllUsers folder (my
   lean; no behaviour change for anyone following the README), or leave it.
2. **R2-L2 / D6:** confirm OZOLogger stays unpinned.
3. **L1:** still open from D5 (drivers and optional updates in the default
   run).

## For Commela

- L4: add the house `SECURITY.md`.
- R2-L3: `-Scope AllUsers -Repository PSGallery` on `README.md:21` and
  `:29`, if Pshelly doesn't take it.

## For Lawra

- L4: `SECURITY.md` wording.
- Carried over from the first review: PSWindowsUpdate's Copyright line
  (manifest, Verified today) is "(c) 2011-2024 Michal Gajda. All rights
  reserved.", with `LicenseUri` pointing at the GitHub LICENSE; whether the
  README should name it as a third-party dependency under its own terms.
