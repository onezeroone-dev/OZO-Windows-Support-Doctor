# Contesta's second audit of the 1.1.0 unit suite (2026-12-13)

Commit 54e602a, branch `development`, version 1.1.0 (unreleased). Re-audit
after Pshelly closed findings 1-14 of
`contesta-audit-2026-12-12.md` (13 accepted) and D7 R2-L1/R2-L3.

**Verdict: green and sound.** 182/182 passed; every one of Pshelly's
claims I checked held. The new Get-OZOReparsePoint / Import-OZOPSWindowsUpdate
tests kill every behaviour-changing mutant I tried. Three small findings
(one partly hollow test, one loose assertion, one environment dependence),
none of which undermines the green. M59 still survives (known harness
limit, accepted).

## Official run

- `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`
  (Bash tool, repo root; the KNOWLEDGE.md agent form of the README command),
  at 54e602a, clean tree: **exit 0; 182 passed, 0 failed, 0 skipped,
  0 inconclusive, 0 not run; 240.55 s** (File 17 in 7.34 s, Functions 108
  in 27.31 s, Script 57 in 205.75 s). Windows 11 Pro 10.0.26300, Windows
  PowerShell 5.1.26100.9818, Pester 6.2.0, unelevated. F2 ran (pwsh
  installed). One run only; no reruns needed.
- Summary quoted: `Tests Passed: 182, Failed: 0, Skipped: 0, Inconclusive: 0, NotRun: 0`.

## Old-code checks

- v1.0.0 (`git show v1.0.0:ozo-windows-support-doctor.ps1`) through
  `-ScriptPath`: **exit 56; 1 passed (E13), 56 failed.** Confirms
  Pshelly's KNOWLEDGE.md claim exactly. R1-R5 failures remain harness-only
  (documented).
- Pre-D7 script (acf408a) with the current Functions and Script tests (my
  copy, child process): 143 passed, 22 failed. Failed: H7 (all 7 cases;
  no `-CommandLineArgument`), LK1-LK3, IM1-IM12. IM1-IM7 fail there only
  because the context's `BeforeEach` mocks Get-OZOAllUsersModulePath and
  Get-OZOReparsePoint, which don't exist in the old script (harness, not
  behaviour); IM8-IM12 fail for the real reason. **LK4 passed on the old
  code** (finding 1). The other new tests (IP1, IP2, DF3, NA7, NA8, WA3,
  MS5, E16, E17, X1, X2) cover code that didn't change, so they pass on
  acf408a by design; they were written to kill mutants, and do.

## Mutants (Contesta's own driver, `%TEMP%\contesta-wsd2\tools\`)

One fresh copy (script + Tests) per mutant, one exact replacement (anchor
must match once), each run in its own child `powershell.exe`, five at
once. Pshelly's mutants re-run from her definitions copied as data; C* new.

- M00 (no change, all three files): 182/182. Setup sound, and no
  timing-dependent failures under parallel load.
- Pshelly's, all **killed** as she reported: M18 (NA7), M24-M26, M28, M29
  (MS5 cases), M51 (E5), M55 (RA1), M58 (W64a-c), M60 (H7 -NoExit, -noe),
  M62 (E1, E12, E16, W64b), M64-M68 (X1 cases), M69 (NA8), M70 (IP1),
  M71 (IM6), M72 (WA3), P1 (IM8), P2 (IM10), P3 (IM11), P4 (LK3),
  P5 (IM1, IM4, IM5, IM9), P6 (X1 domain), P7 (E4, E17), P8 (E16).
- **M59** (`$Host.SetShouldExit` removed): **survived** (57/57), as
  KNOWLEDGE.md records. Accepted harness limit; lab run is where it shows.
- New, around the D7 logic:
  - C1 Get-OZOReparsePoint starts at the parent, skipping the folder: killed (LK2, LK4).
  - C2 skips a missing folder instead of throwing (fail open): killed (LK4).
  - C3 never checks the drive root: survived (equivalent in practice).
  - C4 first listed 2.2.1.5 copy, no all-users filter: killed (IM8).
  - C5 ModuleBase compared without GetFullPath/TrimEnd: killed (IM9).
  - C6 link check starts at the all-users folder, not the version folder: killed (IM10).
  - C7 link check on `$Module.ModuleBase`: survived (equivalent, same folder).
  - C8 import by `$Module.ModuleBase`: survived (equivalent, same folder).
  - C9 `$env:ProgramFiles` instead of GetFolderPath: killed (IM12).
  - C10 signature check on `$Module.ModuleBase`: killed (IM9).
  - C11 `$Links.Count -gt 1`: killed (IM10).
  - C12 Get-OZOReparsePoint stops at the first link: survived (refusal still
    happens; the reason lists only one link). Low.
  - C13 "installed elsewhere only" branch removed: killed (IM8).
  - C14 "not installed" branch removed, so the elsewhere message is used
    with an empty copy list: **survived** (finding 2).

## Findings (for Pshelly)

1. **hollow (partial)** `Tests/Unit/Functions.Tests.ps1` LK4: `Should -Throw`
   passes when Get-OZOReparsePoint doesn't exist at all (it passed against
   acf408a, CommandNotFoundException). It does kill C2 when the function
   exists, so the fail-closed behaviour is covered; the gap is only that
   LK4 alone can't tell "throws because the folder is missing" from "throws
   for any reason". Fix: capture the error and assert its exception chain
   holds a `System.IO.IOException` (GetAttributes raises
   DirectoryNotFoundException or FileNotFoundException, wrapped in
   MethodInvocationException; verified on 5.1). Avoid matching the message
   text, which Windows localises.
2. **hollow (partial)** `Functions.Tests.ps1` IM2: the regex
   `PSWindowsUpdate 2\.2\.1\.5 isn't installed.*Install-Module ...` also
   matches the "installed elsewhere only" message (C14 survived). With no
   2.2.1.5 copy, the code could say "the copy in  wasn't loaded" and IM2
   wouldn't notice. Fix: anchor it, for example
   `^PSWindowsUpdate 2\.2\.1\.5 isn't installed\. Install it in an Administrator PowerShell: Install-Module ...$`,
   or add `Should -Not -Match "the copy in"`.
3. **fragile** LK1-LK3 (and MS4) use the real file system under TestDrive
   (`%TEMP%`). If `%TEMP%` or a parent is a junction or symbolic link (a
   redirected profile, a Dev Drive link), LK1 fails and LK2/LK3 return extra
   paths. Fine on this machine (`%TEMP%` attributes: Directory). Option: a
   `BeforeAll` that calls the real Get-OZOReparsePoint on the TestDrive root
   and `Set-ItResult -Skipped -Because` when it isn't empty, so the failure
   is explained rather than misleading.
4. **note** IM12's first assertion repeats the implementation's own
   expression (`GetFolderPath(ProgramFiles)` + `WindowsPowerShell\Modules`);
   the weight is carried by the second (`-Not -BeLike $env:ProgramFiles*`),
   which killed C9. Acceptable; no action needed.
5. **note** C12: no test with two links in the path, so the reason's list
   isn't checked beyond one entry. Optional: LK5 with a junction parent and
   a junction version folder, expecting both paths.
6. **note** Functions.Tests prints seven `What if:` lines to the console
   (DISM ... "Restart the computer" on target `ZA-XPS-8940`) during the
   official run. Restart-Computer is mocked fail-closed, so nothing
   happened; it's noise in the record that names the real host. Optional:
   capture or suppress the host output in that test.
7. **note** Symbolic links (as opposed to junctions) aren't tested in
   LK1-LK4; creating one needs the symlink privilege, which the unelevated
   runner normally lacks. Same attribute bit, so low risk.

Previous findings 1-14: all closed as Pshelly reports (12 renamed DF2 plus
DF3; 14 now `Set-ItResult -Skipped -Because`, and the runner warns with the
reason). Finding 13 accepted.

## What I read

- In full: the 54e602a diff of the script and all three test files against
  acf408a; `Tests/Support/OZOTestSupport.ps1`; `Tests/Invoke-UnitTests.ps1`;
  KNOWLEDGE.md; my first audit; the new and changed functions
  (Test-OZOModuleSignature, Get-OZOAllUsersModulePath, Get-OZOReparsePoint,
  Import-OZOPSWindowsUpdate, Test-OZOProcessScript); README Testing section.
- Not re-read: unchanged tests and functions (audited 2026-12-12).
- Not checked: lint (PSScriptAnalyzer) not re-run; behaviour on a real
  PSWindowsUpdate install (lab only).
- Working tree left as found; all mutants in `%TEMP%\contesta-wsd2\mut\`.
