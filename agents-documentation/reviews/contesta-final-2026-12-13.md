# Contesta's final run of the 1.1.0 unit suite (2026-12-13)

Commit abbf436, branch `development`, version 1.1.0 (unreleased). Final
official run before release, after the lab run's fix (DECISIONS D8: IU6-IU8
new, PSWindowsUpdate fakes changed to the real shapes) and Commela's
comment-only pass.

**Verdict: green and sound.** 186/186 passed, PSScriptAnalyzer 0 on 5.1 and
pwsh 7. IU6-IU8 and the new fakes match what KNOWLEDGE.md records from the
lab, and they kill the unroll and dedup mutants. One **missing** test: every
install test has a single update, so a dedup key that merged *different*
updates (F04) survives, and could hide one update's failure behind
another's success. It's cheap to add; I recommend adding it before the
merge, but it doesn't make the current green untrustworthy.

## Official run

- `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`
  (Bash tool, repo root; the KNOWLEDGE.md agent form of the README command),
  at abbf436, clean tree before and after: **exit 0; 186 passed, 0 failed,
  0 skipped, 0 inconclusive, 0 not run; 106.91 s** (File 17 in 3.14 s,
  Functions 112 in 10.04 s, Script 57 in 93.69 s). Windows 11 Pro
  10.0.26300, Windows PowerShell 5.1.26100.9818, Pester 6.2.0, unelevated.
  One run; no reruns.
- Summary quoted: `Tests Passed: 186, Failed: 0, Skipped: 0, Inconclusive: 0, NotRun: 0`.
- The run printed eight `What if:` lines; KNOWLEDGE.md line 173 says seven
  (IU6 added one). Expected, documentation only (note 4).

## Lint

- `Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1`,
  PSScriptAnalyzer 1.25.0: **0 findings** on Windows PowerShell
  5.1.26100.9818 and on pwsh 7.6.11.

## Old-code check

- Pre-fix script (`git show 41b4c78:ozo-windows-support-doctor.ps1`) in a
  copy of the repo with today's tests, update tests only (driver below):
  20 passed, 4 failed: **IU6, IU7, IU8, U3**. Confirms the KNOWLEDGE.md and
  D8 claim exactly.

## Audit of the D8 change

Against KNOWLEDGE.md "Facts about PSWindowsUpdate 2.2.1.5" and "Verified in
the AD lab".

- **Search fake** (`Tests/Support/OZOTestSupport.ps1:221`): writes one
  `Collection[PSObject]` holding every update, or nothing when there are
  none. Faithful to the lab (`@(Get-WindowsUpdate).Count` 1 with four
  pending; 0 with none). The unary comma is the right way to keep it whole
  in a 5.1 script function; F01 below proves the fake really arrives as one
  object (U3 goes red without the unroll).
- **Install fake** (`OZOTestSupport.ps1:222`): writes the same object three
  times, `Result` a string, `RebootRequired` a Boolean. Faithful to what was
  seen (three identical records for KB5007651); that they're one object
  written per stage is Inferred in KNOWLEDGE.md, and the fake follows that
  inference.
- **IU6** (`Tests/Unit/Functions.Tests.ps1:638`): collection of two; asserts
  the count and both names in the log line. Sound; killed F01.
- **IU7** (`Functions.Tests.ps1:649`): empty collection; asserts "no pending
  updates" and no install. The real module writes nothing in that case, and
  the test's name says so honestly; it guards against counting an empty
  collection as one update. Sound; killed F01.
- **IU8** (`Functions.Tests.ps1:656`): one failed update written three
  times; asserts Failed and exactly one warning. Sound; killed F03.
- **U3** (`Tests/Unit/Script.Tests.ps1:275`): now runs through the
  collection-shaped stub; killed F01.

## Mutants

Each in its own copy of the repo under `%TEMP%\contesta-wsd-final\<ID>`,
driver `%TEMP%\contesta-wsd-final\tools\run-mutant.ps1` (Functions.Tests
and Script.Tests, filtered to the Install-OZOWindowsUpdate context, the
"Windows updates" and "-WhatIf" Describes and the install-throws case: 24
tests). Survivors were then run against the full suite with the copy's own
`Tests\Invoke-UnitTests.ps1`. The project's files weren't touched.

| ID | Change in `Install-OZOWindowsUpdate` | Result |
|---|---|---|
| F00 | none (control; byte-identical copy) | 24/24 pass |
| F01 | drop the search unroll (line 1137) | **killed** by IU6, IU7, U3 |
| F02 | drop the install unroll (line 1162) | survived, full suite 186/186; **equivalent** for the observed shape (note 1) |
| F03 | iterate `$Results`, not `$Latest.Values` (no dedup, line 1181) | **killed** by IU8 |
| F04 | constant dedup key (`$Latest["one"] = $Update`, line 1178) | **survived**, full suite 186/186, exit 0 (finding 1) |
| F05 | keep the *first* result per update, not the last (line 1178) | survived, full suite 186/186, exit 0; equivalent while the stages are one object (finding 2) |

## Findings

1. **missing** (medium; Pshelly). No test has more than one update in the
   install results, so nothing checks that the dedup keeps different
   updates apart. F04 (every update under one key) survives the whole
   suite. A realistic regression of the same kind, such as misspelling both
   property names so every key is "", would keep only the last update's
   result: a failed update followed by a successful one would be hidden,
   the task would say Succeeded and the run would exit 0. Test to add in
   the Install-OZOWindowsUpdate context: mock `Install-WindowsUpdate` to
   write two objects, each three times, in stage order:
   `KB1 One Result Failed RebootRequired $true` (x3) then
   `KB2 Two Result Installed RebootRequired $false` (x3). Assert: Status
   Failed; exactly one warning matching `*Unable to install Windows update KB1 One*`;
   no warning naming KB2; RestartNeeded True (KB1's restart isn't lost to
   KB2's result). Optionally a Script.Tests twin with two `UpdateResults`.
2. **missing** (low; Pshelly). The code keeps the *last* result per update
   because "the last one holds the outcome" (comment at line 1173), but the
   fakes write one identical object three times, so keeping the first (F05)
   is indistinguishable. In the lab the three records were identical, and
   one object per stage is Inferred, so F05 is equivalent today. If a
   future PSWindowsUpdate writes distinct per-stage objects, only "last"
   is right. Test to pin it: one update written as three distinct objects,
   `Result` "Accepted", then "Downloaded", then "Failed"; assert Status
   Failed and one warning. Cheap; optional.
3. **note** (Pshelly). The context's default search mock
   (`Functions.Tests.ps1:600`) still writes one bare object, not the real
   collection, so IU1-IU5 run on the old shape. Harmless (it also shows the
   unroll tolerates a bare object), and IU6/IU7 and every Script.Tests run
   use the real shape. Leave it, or switch the default to the collection
   and keep one test that names the bare-object shape.
4. **note** (Pshelly or Commela). `agents-documentation/KNOWLEDGE.md:173`
   says a run prints seven `What if:` lines and names RP2, NA5, IU1, RC3;
   it's now eight, IU6 included.
5. **note**. The install unroll (line 1162) is defensive: the lab saw
   `Install-WindowsUpdate` write one object per update per stage, so `@()`
   alone gives the same result and F02 is equivalent. Fine to keep; a test
   that has `Install-WindowsUpdate` write one collection would pin it if the
   team wants the defence covered.
6. **note**. Two results with neither `KB` nor `Title` would share the key
   "" and collapse into one. The real objects always carry a `Title`
   (Verified for the four updates seen), so this is theoretical.

Carried forward, unchanged: M59 (`SetShouldExit`) equivalent with today's
modules (KNOWLEDGE.md, confirmed in the lab); H5 reads the real HKLM build
number (accepted).

## What I read

- In full: KNOWLEDGE.md; DECISIONS.md D8; the diff `41b4c78..abbf436` of the
  script and tests; `Install-OZOWindowsUpdate`; the Install-OZOWindowsUpdate
  context of Functions.Tests; the "Windows updates" Describe of
  Script.Tests; the PSWindowsUpdate stubs; `Tests/Invoke-UnitTests.ps1`.
- Sampled: the rest of OZOTestSupport.ps1 and Functions.Tests (headers,
  the outer `BeforeAll`); LOG.md's recent entries.
- Not re-audited: the tests that didn't change since my second audit
  (`contesta-audit-2-2026-12-13.md`); the full suite ran and passed.
- Not checked: anything in the lab (not asked for); whether the real
  per-stage objects are one object (Inferred in KNOWLEDGE.md).

## Confirming run at 4b2f083

After Pshelly's tests-only follow-up (IU9-IU11, default search mock, KNOWLEDGE What-if count; LOG.md 2026-12-13).

**Verdict: green and sound.** 189/189, lint 0, findings 1-4 closed.

- `env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`
  (Bash tool, repo root), at 4b2f083, clean tree before and after: **exit 0;
  189 passed, 0 failed, 0 skipped, 0 inconclusive, 0 not run; 118.49 s**
  (File 17 in 3.21 s, Functions 115 in 10.19 s, Script 57 in 105.06 s; slower
  than usual because the mutant runs shared the machine). Windows 11 Pro
  10.0.26300, Windows PowerShell 5.1.26100.9818, Pester 6.2.0, unelevated.
  One run, no reruns. Quoted: `Tests Passed: 189, Failed: 0, Skipped: 0, Inconclusive: 0, NotRun: 0`.
  Eight `What if:` lines, as KNOWLEDGE.md now says.
- `Invoke-ScriptAnalyzer -Path . -Recurse -Settings .\PSScriptAnalyzerSettings.psd1`,
  PSScriptAnalyzer 1.25.0: **0 findings** on 5.1.26100.9818 and pwsh 7.6.11.
- **IU9** (`Tests/Unit/Functions.Tests.ps1:668`): exactly finding 1's set-up
  and all four assertions (Failed, RestartNeeded True, one KB1 warning, no
  KB2 warning). Closes finding 1.
- **IU10** (`Functions.Tests.ps1:681`): Accepted, Downloaded, Failed as
  distinct objects; asserts Failed and one warning, as asked. Closes finding 2.
- **IU11** (`Functions.Tests.ps1:691`) and the default search mock
  (`Functions.Tests.ps1:601`): the default is now the real one-collection
  shape, and IU11 keeps the bare-object shape named. IU1-IU5 still assert
  what they did. Closes note 3.
- KNOWLEDGE.md What-if count now eight with the right sources. Closes note 4.
- Mutants, rebuilt from 4b2f083 with the same `make-mutants.ps1` in
  `%TEMP%\contesta-wsd-confirm\<ID>`, same filtered driver (now 27 tests):
  F00 (byte-identical control) 27/27 pass; **F04 killed** by IU9 alone
  (26/1); **F05 killed** by IU10 alone (26/1). The project's files weren't
  touched.
- Notes 5 and 6 stand as notes (F02 equivalent; empty KB and Title key
  theoretical). Nothing new found.
- Read in full: the diff `21d6714..4b2f083`; the Install-OZOWindowsUpdate
  context. Not re-audited: the rest of the suite (it ran and passed).
