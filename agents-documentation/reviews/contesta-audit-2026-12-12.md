# Contesta's audit of the 1.1.0 unit suite (2026-12-12)

Recorded by the consultant from Contesta's report, because her job ended
before she wrote this file. Her mutation phase 3 (survivors re-run against
Script.Tests) was unfinished: M09-M13 done; M18, M37-M39, M41, M42, M50,
M51, M55, M58-M60 and M62 not run. Driver and mutants:
`%TEMP%\contesta-wsd\tools\`.

**Verdict: green with gaps.** Existing tests prove what they claim; no
hollow assertions. Several D5/D6 error paths and one fail-open path are
untested.

## Official run

- `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`
  at 3c3e3e3 (later commits docs only): exit 0, 142 passed, 0 failed,
  0 skipped, 195.67 s (File 17, Functions 77, Script 48). Windows 11 Pro
  10.0.26300, PowerShell 5.1.26100.9818, Pester 6.2.0, unelevated; W64a-c
  ran for real.
- Old-code check against v1.0.0: exit 47, 1 passed (E13), 47 failed, mostly
  for real reasons. **Harness limit:** R1-R5 fail on v1.0.0 only because its
  Wow64 check is inline and the stub can't fake it; W64a-c cover those
  defects for real.

## Mutants

- M00 (no change) 94/94: setup sound.
- Killed in phase 1 (File+Functions), 37 of 63: M01-M08, M12, M14-M17,
  M19-M23, M27, M30-M36, M40, M43-M49, M52-M54, M56, M57, M61, M63.
  Phase 3 killed M09 (E12), M10 (E13), M11 (E14), M13 (E15).
- **Survived the full suite:** M64 DNS flush exception counted Succeeded;
  M65 Install-WindowsUpdate exception Succeeded; M66 adapter listing
  exception Succeeded; M67 sfc start exception Succeeded; M68 gpupdate start
  exception Succeeded; M69 a later adapter's Warning overwrites an earlier
  Failed; M70 Invoke-OZOProcess always returns 0; **M71 a throwing signature
  check returns Imported=$true (fail open)**; M72 a throwing wait status read
  gives up at once.
- Survived File+Functions, unreachable from Script.Tests: M24 `.exe`, M25
  `.cat`, M26 `.cdxml` not treated as code; M28 no `-Recurse`; M29 no
  `-Force`.

## Findings (for Pshelly)

1. `ozo-windows-support-doctor.ps1:247-258` Invoke-OZOProcess never runs for
   real (M70): `$env:ComSpec /c exit 3` expects 3; `/c exit 0` expects 0.
2. `:991-994` fail-open (M71, security): Test-OZOModuleSignature throws ->
   Imported $false, Reason "Unable to check the signatures", no
   Import-Module; also Get-Module -ListAvailable throws (`:978-981`).
3. `:908-910` signature check coverage (M24-M26, M28, M29): unsigned
   `x.exe`, `x.cat`, `x.cdxml`, `en-US\planted.ps1`, a hidden `.ps1`,
   optionally `PLANTED.PS1`; each exactly one Fail.
4. Error paths (M64-M68): the fakes `DnsThrows`, `InstallThrows`,
   `AdapterListThrows` (`Tests/Support/OZOTestSupport.ps1:96,98,113`) and
   `ProcessThrows='sfc.exe'`/`'gpupdate.exe'` are unused; each test asserts
   its warning line, Failed, exit 1, later tasks still run. `RenewReturn`
   (:100) and `DomainThrows` (:106) are unused too.
5. `:784-788` status precedence across adapters (M69): first fails disable,
   second never Up -> Failed, both attempted.
6. `:640-643` Wait-OZONetworkAdapter catch (M72): throws once, then Up ->
   $true, one Start-Sleep.
7. InterfaceIndex tested only with ifIndex 20 (M18, expected): add 7, or
   two adapters.
8. Relaunch passthrough of `-Verbose`/`-Debug` (`:218`, M55): add to RA1.
9. Test-OZOProcessScript (`:1228`): positive cases and the `-NoExit` clause
   (M60); SetShouldExit (`:1346`, M59) unknown.
10. Join formats with two items: "Detected a pending reboot: A, B." and
    "These tasks failed: X, Y.".
11. DISM RestartNeeded with a non-Healthy image -> exit 1, not 3010.
12. `Functions.Tests.ps1:177` DF2's name says "stops on a CIM error" but
    checks only `-ErrorAction Stop`: rename or add the throw case.
13. `Functions.Tests.ps1:103` H5 reads real HKLM `CurrentBuild` (read-only;
    acceptable).
14. `File.Tests.ps1:28` F2 `-Skip:` without a reason.
15. M50 cosmetic; no action.

## Phase 3 update (Contesta's second report, same day)

- Killed against Script.Tests: M37 (D3), M38 (N9), M39 (N8), M41 (N2),
  M42 (N5, N6), besides M09-M13.
- Survived: **M18** (DHCP filter with a constant ifIndex 20), confirming
  finding 7; M50 (cosmetic, no action).
- Not finished: M51, M55, M58, M59, M60, M62 (expected: M51, M58, M62
  killed; M55, M60 survive; M59 unknown). Verdict unchanged.
