# Security review: OZO Windows Support Doctor (2026-12-12)

Reviewer: PaulBlart. Branch `development`, script v1.0.0 (unchanged by this
review). Scope as briefed by the consultant: the script, README.md,
`agents-documentation/KNOWLEDGE.md` and the onboarding plan; focus on the
third-party PSWindowsUpdate module, `-AcceptAll`, the relaunch, and anything
an unelevated user could plant that the elevated script runs. Pshelly's code
review runs in parallel; I cross-reference her bugs where they have a
security side.

Labels: **Verified** (observed or tested here, with evidence) ·
**Inferred** (reasoned, not tested) · **From memory** (not re-checked
against the source today).

## Summary

| ID | Severity | Location | Finding |
|---|---|---|---|
| M1 | Medium | `ozo-windows-support-doctor.ps1:1`, `README.md:16-20` | PSWindowsUpdate and OZOLogger are loaded elevated with no version, repository, scope or publisher check |
| L1 | Low | `:221` | `Install-WindowsUpdate -AcceptAll` installs drivers, optional and preview updates, and upgrades where offered |
| L2 | Low | `:1`, `:89`, `:101`, `:199`, `:115`, `README.md:19`, `:26` | Code and tools found through the user's module path, script folder and `$Env:SystemRoot` |
| L3 | Low | `:33` | `-WhatIf` is advertised but installs updates and cycles adapters for real |
| L4 | Low | repository | No `SECURITY.md` in a public repo |
| I1-I4 | Informational | various | Reachability check, relaunch flags, reboot, no secrets handled |

**No critical or high findings.** The script handles no secrets and opens
nothing to the network. The most important item is M1: a compromise of
either module's Gallery package becomes code running as administrator on
every machine a technician runs this on.

## Threat model (short)

- **What's worth protecting:** the machine being repaired, and the
  technician's administrator session on it (the script runs elevated and
  interactively, often on someone else's computer).
- **Who might attack it:**
  1. Someone who gains publishing rights to PSWindowsUpdate (a single
     third-party maintainer) or OZOLogger on the PowerShell Gallery.
  2. Unelevated code running as the account that later elevates to run the
     script.
  3. A standard user of the machine, when a technician elevates with a
     separate admin account.
- **Entry points:** the two Gallery modules and the script's own install
  location; PSModulePath; the process environment; Windows Update content.

## Findings

### M1 (Medium): third-party and OZO modules are trusted with no pin or publisher check

- **Where:** `:1` (`#Requires -Modules OZOLogger,PSWindowsUpdate`, any
  version), `README.md:19` (`Install-Module OZOLogger,PSWindowsUpdate`: no
  `-Repository`, `-RequiredVersion` or `-Scope`).
- **Weakness:** CWE-494 (Download of Code Without Integrity Check), CWE-829
  (Inclusion of Functionality from Untrusted Control Sphere).
- **What I checked (Verified today, scratch folders since deleted):**
  - PowerShell Gallery: PSWindowsUpdate 2.2.1.5, published 2024-07-20,
    author and sole owner Michal Gajda; project
    https://github.com/mgajda83/PSWindowsUpdate. No release for about 2.4
    years.
  - `Save-Module -RequiredVersion 2.2.1.5`: `PSWindowsUpdate.dll`, `.psm1`,
    `.psd1` and `.Format.ps1xml` are Authenticode **Valid**, signer
    `CN=PowerClouds Michal Gajda, O=PowerClouds Michal Gajda, L=Warszawa,
    C=PL`, issuer `Certum Code Signing 2021 CA`, thumbprint
    `44F9A4D2BB68267E25C23A70F7DE78C112785BC3`, timestamped by Certum
    Timestamp 2023 (the certificate expired 2025-04-13, so a future release
    will be signed with a different certificate). `PSWindowsUpdate.dll`
    SHA256 `A82AD86FB4C59748F474151BCA43EADABA86A64DF252DED768FCF6219E2B8A6A`.
    The DLL is the root module: compiled code, not reviewable as script.
  - No advisories found: OSV and the GitHub Advisory Database don't cover the
    PowerShell Gallery ecosystem, so absence there proves little.
- **Attack path:** an attacker publishes a malicious PSWindowsUpdate (stolen
  API key, account takeover). Every technician who installs or updates it,
  then runs this script, runs the attacker's DLL as administrator on the
  machine being repaired. `#Requires` doesn't check versions or signers, so
  even a pinned install command wouldn't stop a later `Update-Module`.
- **Why Medium:** low likelihood, high impact, and the module is a single
  point of failure maintained by one person outside OZO; consistent with
  the sibling project's M1 (Event Log Provider Setup, D6, D11).
- **Fix direction (Pshelly; the human decides the pin policy):**
  - README: `Install-Module PSWindowsUpdate -RequiredVersion 2.2.1.5
    -Repository PSGallery -Scope AllUsers`, and the same for OZOLogger at its
    pinned version.
  - Script: `#Requires -Modules @{ModuleName='PSWindowsUpdate';
    RequiredVersion='2.2.1.5'}` (and OZOLogger), and before importing, check
    the module's files: Authenticode `Valid` plus the pinned thumbprint, or
    pinned SHA256 hashes as D11 chose for OZOLogger. Fail with exit 1 on a
    mismatch.
  - Friction: a one-time install command for technicians; a new
    PSWindowsUpdate release needs a release of this script.
  - **Alternative worth weighing:** drop the dependency and call the Windows
    Update Agent COM API (`Microsoft.Update.Session`) directly; that removes
    third-party code from the elevated path entirely. Larger change; Pshelly
    to judge.
- **Test:** with a stub module whose signature is `NotSigned` or whose
  thumbprint differs, the script exits 1 before any task runs.

### L1 (Low): `-AcceptAll` scope

- **Where:** `:218`, `:221`.
- **Evidence (Verified, the module's own help, `PSWindowsUpdate.dll-Help.xml`
  2.2.1.5):** `-UpdateType`: "Default value contains all updates" (software
  and drivers); `-BrowseOnly` not set, so optional updates are included;
  `-AcceptAll`: "Do not ask confirmation for updates. Download or Install
  all available updates." `RootCategories` include `Drivers` and
  `Upgrades`. Updates come from the machine's configured service (WSUS when
  set by policy), so on a WSUS-managed machine only approved updates appear.
- **Risk:** mainly availability, not compromise: content is
  Microsoft-signed through Windows Update. On unmanaged or WUfB machines the
  script can install optional preview updates, third-party drivers and,
  where offered, feature upgrades that the organisation's policy would have
  held back (whether a direct WUA search honours WUfB deferrals is **From
  memory**, unverified). A bad driver on a repair visit is the realistic
  harm.
- **Fix direction (Pshelly; the human decides, it changes default
  behaviour):** keep today's behaviour by default for backwards
  compatibility, and add an opt-in narrower mode, or the reverse with a
  release note. Options: `-NotCategory 'Drivers','Upgrades'` and
  `-BrowseOnly:$false`; log the titles of what was installed.
- **Test:** the chosen parameters reach a mocked `Install-WindowsUpdate`.

### L2 (Low): things an unelevated user could plant

- **Where and what:**
  1. **Module path:** `#Requires -Modules` (`:1`) and command autoloading
     for `Repair-WindowsImage` (`:115`), `Clear-DnsClientCache`,
     `Get-NetAdapter` etc. search PSModulePath, whose first entry is the
     elevating account's own `Documents\WindowsPowerShell\Modules`, writable
     without elevation (and synced from OneDrive when Known Folder Move is
     on). With PowerShellGet 2.x the README's commands install there by
     default (`-Scope CurrentUser`, From memory of the Install-Module docs).
  2. **The script itself:** `Install-Script` (`README.md:26`) installs to
     `Documents\WindowsPowerShell\Scripts` by default under PowerShellGet
     2.x (From memory), also writable unelevated.
  3. **`$Env:SystemRoot`:** `sfc.exe` (`:101`), `gpupdate.exe` (`:199`) and
     the relaunched `powershell.exe` (`:89`). An elevated process inherits
     the user's `HKCU\Environment`; the known UAC-bypass pattern uses
     `windir` there. Whether a user-level `SystemRoot` also overrides is
     **Inferred**, not verified; treat it the same way.
- **Weakness:** CWE-426 (Untrusted Search Path), CWE-427.
- **Attack path:** malware running as the technician's (or a local admin
  user's) unelevated session plants a module, edits the script, or sets an
  environment variable; the next elevated run executes it as administrator.
- **Why Low:** needs code already running as the same account that
  elevates, and UAC is not a security boundary. When a technician elevates
  with a separate admin account, the end user can't reach that profile.
- **Fix direction (Pshelly):** README installs with `-Scope AllUsers` for
  modules and script; `[Environment]::SystemDirectory` for `sfc.exe` and
  `gpupdate.exe`, `[Environment]::GetFolderPath('Windows')` for `SysNative`
  (sibling D6/L2 pattern). The M1 signature check covers the module case.
- **Test:** with `$env:SystemRoot` set to a scratch folder, resolved tool
  paths are still the real ones.

### L3 (Low): `-WhatIf` runs everything

- **Where:** `:33` (`SupportsShouldProcess`), no `ShouldProcess`.
  Pshelly's must-fix.
- **Security side:** a technician previewing with `-WhatIf` gets updates
  installed (drivers included, L1) and adapters cycled, which can cut off a
  remote session. CWE-684.
- **Fix direction (Pshelly):** `ShouldProcess` around each task, with
  `ConfirmImpact = 'High'` on reboot and adapter cycling.
- **Test:** with `-WhatIf`, no mocked state-changing command is called.

### L4 (Low): no `SECURITY.md`

- Public repo with no vulnerability-reporting route. Secret scanning and
  push protection are on (**Verified**, `gh api`). Fix: the house
  `SECURITY.md`.

### Informational

- **I1, reachability check (`:214`):** always true (Pshelly's finding), and
  plain HTTP to `catalog.update.microsoft.com` port 80 is only a probe, not a
  trust decision; Windows Update verifies what it installs. No security
  impact.
- **I2, relaunch (`:89`):** `-ExecutionPolicy Bypass` adds no risk (not a
  security boundary; Group Policy overrides it, From memory).
  `-WindowStyle Hidden -NonInteractive` on an interactive tool hides the
  child, and `-Reboot` is dropped; correctness for Pshelly.
- **I3, reboot (`:280`):** `Restart-Computer -Force` only with the
  operator's `-Reboot`. Fine.
- **I4, secrets and logging:** the script handles no credentials and logs
  only task results and disk sizes. `git log -p --all` grep for passwords
  and keys: nothing.

## What I read, ran and couldn't check

- **Read in full:** the script, README.md, KNOWLEDGE.md, the onboarding
  plan; the sibling project's security review and DECISIONS D6 and D11 for
  consistency.
- **Ran:** `Save-Module PSWindowsUpdate -RequiredVersion 2.2.1.5` into a new
  empty temp folder (never imported), `Get-AuthenticodeSignature`,
  `Get-FileHash`, help XML read; folder deleted. `Invoke-ScriptAnalyzer`
  1.25.0 on PowerShell 7.6.11: 3 Warning (`PSAvoidUsingEmptyCatchBlock`
  `:262`, `PSAvoidUsingWMICmdlet` `:164`, `:194`), 2 Information; no security
  rules. PowerShell Gallery package page.
- **Not done:** no run of the script (lab client VM only, when asked); the
  HKCU `SystemRoot` proof; a review of PSWindowsUpdate's compiled code.
  gitleaks, osv-scanner and Semgrep aren't installed.

## Decisions for the human

1. **M1:** pin PSWindowsUpdate to an exact version with a thumbprint or hash
   check (my lean, matching D6/D11), or replace it with direct WUA COM calls.
2. **L1:** whether drivers, optional updates and upgrades stay in the
   default run.

## For Lawra

PSWindowsUpdate's Gallery page shows "(c) 2011-2024 Michal Gajda. All rights
reserved." with a LICENSE link on GitHub. The script doesn't redistribute it
(technicians install it themselves), but she may want to confirm its licence
permits the documented use and whether the README should name it as a
third-party dependency under its own terms. `SECURITY.md` wording (L4).
