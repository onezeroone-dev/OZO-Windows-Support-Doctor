# Session log

## 2026-12-23 (tests: no exact module version pins)

Agents: the consultant, Pshelly (fix), Contesta (audit and official run).
- `#Requires` tests pinned OZO 1.10.0 and OZOFiles 1.3.0 and went red when OZO 1.11.0 and OZOFiles 1.4.0 were released (28 failures across five callers). They now read the version from each dev manifest and the minimum from the script's `#Requires` (KNOWLEDGE.md note); the base-path check is kept. Test-only; the script is unchanged.
- Results (Contesta, unelevated, pwsh 7.6.11 and 5.1.26100): 198 passed, 0 skipped, exit 0 in 5.1 (the suite is 5.1 only); PSSA 0 on the changed file. Skips: the by-design 5.1 refusal cases.
- Mutants: Pshelly on OZO-Lab-Create-VMs, all killed: #Requires minimum above dev; same-version copy ahead in PSModulePath; 1.99.0 copy ahead. Contesta: MC1 (Support-Doctor, bare `OZO` in #Requires) killed; MC2 (Installer-Customizer, dev OZO 1.12.0) survived as intended, a control; MC3 (Installer-Customizer, #Requires equal to dev) RQ1 passes, >= holds.
- Open, optional: the `#Requires` minimums are still hard-coded in a few tests by design (OZOFiles STATUS step 3).

## 2026-12-19 (README credit: Claude only)

Agents: the consultant, Commela (README edit), Lawra (wording review).
- Acknowledgements in the root README now credits Claude (Anthropic) and Claude Code only,
  not individual agents (the human's decision; wording rules in Orchestrator
  `claude/agents/commela.md`). Contributors below stays the internal record.
- Documentation only; no tests run. Before a release, check the credit's versions
  ("Version N was" versus "and later") still match.

## 2026-12-18 (release v1.1.1, consolidation Phase 4)

- Agents: consultant (merge-release; the human approved the draft).
- Squash-merged `development` into `main` (PR #3, merge `b6b1cf0`); release v1.1.1: https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor/releases/tag/v1.1.1. `development` rebuilt from `main`.
- Next: the human publishes with OZO-Publish-PowerShell 2.0.2; the consultant verifies.

Newest first. Use 3–6 lines per session.

## 2026-12-17 (Contesta: pre-publication re-run of 1.1.1 at `5bc7c7d`; green)

- Agents: Contesta. Code and tests not edited.
- Official run, unelevated, the documented command from the repo root through Git Bash (`env -u PSModulePath powershell.exe -NoProfile -ExecutionPolicy Bypass -File '.\Tests\Invoke-UnitTests.ps1'`): **198 passed on Windows PowerShell 5.1.26100.10248** (Pester 6.2.0, Windows 11 10.0.26300), exit 0, none skipped (W64a/b ran: 32-bit PowerShell present). Includes the two tests added after the audit (`2076d31`).
- Refusal: F2 (PowerShell 7 refuses it) ran and passed; F3 checks the `#Requires` line statically. The suite has no child-process run against the installed OZO 1.9.1 and OZOFiles 1.2.0 (line 1 requires elevation, so an unelevated `-File` child stops there first); the module refusal was verified in the Phase 3 lab (Pshelly). Note only.

## 2026-12-16 (Pshelly, consolidation Phase 3 lab run)

1.1.1 (`f4b0a1c`) run from SysWOW64 as SYSTEM in a scheduled task on the OZO
AD Lab client, with dev OZO 1.10.0 and OZOFiles 1.3.0 installed: modules
resolved in both hosts; the relaunch ran the 64-bit child (Sysnative,
`-ExecutionPolicy Bypass -NonInteractive -File ... -SkipNetworkAdapterReset`),
which stopped at the designed "Please run this script in an interactive
session." refusal; exit 1 came back through LastTaskResult. Before the install
(OZO 1.9.1 and OZOFiles 1.2.0 only), PowerShell refused with
ScriptRequiresMissingModules, exit 1. Found: 32-bit Windows PowerShell has its
own LocalMachine execution policy (unset, so Restricted, on the client), so a
32-bit start needs `-ExecutionPolicy`; README Notes updated (Commela). A full
exit 0/3010 run through the relaunch can't happen as SYSTEM by design and
wasn't run. Details: `claude/labs/ozo-ad-lab.md` in Orchestrator, "Consolidation
Phase 3 lab run (2026-12-16, Pshelly)".

## 2026-12-16 (Pshelly, consolidation Phase 2)

1.1.1 on `development`: the local copies of nine functions replaced by OZO
1.10.0 and OZOFiles 1.3.0 (`#Requires` minimums), README, SECURITY, CHANGELOG.
Suite 197 pass on 5.1 (new XC1-XC3, PR7, PR8, F9); PSSA 0 on 5.1 and 7.6.
v1.1.0 passes all but the 6 new XC tests; four mutants killed. Real 32-bit
relaunch through the dev OZO on the workstation: 64-bit child, exit 3010.
Not pushed: Contesta audits first; SYSTEM-context lab check is Phase 3.

## 2026-12-13 (consultant, Gallery check)

The human published 1.1.0. `-VerifyOnly`: Verified. Independent check: nupkg
id/version right, dependency OZOLogger, signature Valid (Sectigo, timestamped),
script equals `git archive` of v1.1.0 plus the signature block.

## 2026-12-13 (consultant, merge-release)

The human approved the release and D8. CHANGELOG date set to 2026-Dec-13;
PR #2 squash-merged (`5bdb64d`); released v1.1.0:
https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor/releases/tag/v1.1.0
`development` rebuilt from `main`. Next: the human publishes; consultant verifies.

## 2026-12-13 (consultant, handoff)

Agents: consultant, Pshelly, Commela, Lawra, Contesta.
Lab run, D8 fix, screenshot, Commela's docs pass, Lawra's check (clean),
Contesta final audit and confirming run: green and sound, 189. The human
approved D5-D7 (D9); old feature branch deleted; Publish JSON at 1.1.0.
Next: the human's OK, then merge-release.

## 2026-12-13 (Contesta, confirming run at 4b2f083)

- 189/189 on 5.1.26100.9818, Pester 6.2.0, exit 0, 118.49 s; PSScriptAnalyzer 1.25.0 0 on 5.1 and pwsh 7.6.11. IU9-IU11 assert what was asked; F04 killed by IU9, F05 by IU10 (fresh temp copies). Verdict: green and sound (`reviews/contesta-final-2026-12-13.md`).

## 2026-12-13 (Pshelly, Contesta's final-run findings 1-4)

- Tests only, no script change: IU9 (two updates, KB1 failed with restart then KB2 installed: Failed, one KB1 warning, none for KB2, restart kept), IU10 (three distinct stage objects, last is Failed), IU11 (bare search object still counted). Default search mock now the real one-collection shape; IU1-IU5 unchanged in meaning.
- Mutants in temp copies, Install context only: F04 survives the old tests (12/12), killed by IU9; F05 survives the old tests, killed by IU10; F00 control 15/15.
- Full suite on 5.1.26100.9818, Pester 6.2.0: 189 passed, exit 0, 105.97 s; eight `What if:` lines (KNOWLEDGE corrected). PSScriptAnalyzer 0.

## 2026-12-13 (Contesta, final run before release)

- Official run at abbf436 on 5.1.26100.9818, Pester 6.2.0: 186/186, exit 0, 106.91 s. PSScriptAnalyzer 1.25.0: 0 on 5.1 and pwsh 7.6.11. Verdict: green and sound (`reviews/contesta-final-2026-12-13.md`).
- D8 audited: the fakes match the lab's shapes; IU6, IU7, IU8 and U3 fail on the pre-fix script (41b4c78), as claimed.
- Mutants F01 (no search unroll) and F03 (no dedup) killed; F02 (no install unroll) and F05 (keep first) equivalent today; F04 (one dedup key for all updates) survives: a two-update install test is missing (Pshelly, recommended before the merge).

## 2026-12-13 (Commela, docs check after the lab run)

- README: screenshot alt text and caption polished against the image (Windows Terminal, the `PendingFileRenameOperations` line explained, exit code 0 not shown); untrusted-PSGallery prompt noted in Prerequisites; Notes name PowerShell Direct as refusing and give the lab's run times; Pshelly credited for lab testing (README and Contributors).
- Comments only: `Install-OZOWindowsUpdate` search comment split (unroll explanation moved inside `Try`), install and result-loop comments added; IU8 lead comment and the stub-block comment reworded. No logic change.
- CHANGELOG unchanged: the D8 bug never shipped (1.0.0 unaffected).

## 2026-12-13 (Pshelly, lab run on the rebuilt AD lab)

- First real runs on the Windows 11 client (`WIN-4AEOJJVTM8K`): PSWindowsUpdate 2.2.1.5 installed for all users, passes the signature check, imported by path. Exit codes 1, 3010 and 0 all seen for real.
- D6 settled: SFC exited 0 after really repairing an altered `calc.exe`. M59 not triggered by the real modules (`SetShouldExit` kept as a guard).
- Bug found and fixed test first: `Get-WindowsUpdate` writes one collection, so the log said "Found 1 pending Windows updates: ."; `Install-WindowsUpdate` writes each update once per stage. IU6-IU8 new; 186 pass, PSScriptAnalyzer 0. D8 for the human to review.
- New screenshot of a 1.1.0 run (lab account, `C:\Scripts`), README alt text and caption updated for Commela to polish.

## 2026-12-13 (consultant, independent cycle continued)

- Agents: consultant, Pshelly (D7, Contesta's findings, test hardening, log wording), Contesta (re-audit), Lawra (licensing, SECURITY.md), Commela (M3 docs pass).
- Pshelly: 142 -> 182; Contesta's M18-M72 killed except M59 (harness limit); new P1-P8 killed.
- Contesta's re-audit: green and sound, 182/182; her mutants C1-C14 (C3, C7, C8 equivalent; C12, C14 survived, then killed by Pshelly's LK5 and IM2 fixes; NOFN killed). Now 183.
- Lawra: SECURITY.md, licence texts; Commela: help, comments, README, credits. Screenshot (1.0.0, personal names) to be replaced from the lab.
- Next: lab run on the rebuilt AD lab, then Contesta's final run and merge-release.

## 2026-12-12 (consultant, independent cycle)

- Agents: consultant, Pshelly (M2 review, then fixes and suite), PaulBlart (security reviews 1 and 2), Linny (policy answers), Contesta (audit).
- `development` created from the feature branch; `.gitattributes`; fix scope D2-D7 decided by the consultant on the human's behalf.
- 1.1.0 on development: 142 unit tests, 0 PSScriptAnalyzer findings; 47 of 48 whole-script tests fail on v1.0.0.
- Contesta: 142/142, exit 0, 195.67 s; green with gaps; mutants M00-M72 in `reviews/contesta-audit-2026-12-12.md` (phase 3 unfinished).
- Next: Pshelly fixes D7 and Contesta's findings; re-audit; Commela and Lawra; merge-release.

## 2026-12-04

- Agents: consultant, Pshelly
- Onboarded the project on `feature/windows-health-maintenance-tasks`: created agents-documentation/ and the CLAUDE.md pointer; no code or project docs changed.
- Pshelly reviewed what the branch adds (`CheckDiskFreeSpace`, `CheckPendingReboot`; not yet documented or versioned) and ran PSScriptAnalyzer (3 Warning, 2 Information).
- Recorded likely bugs (always-true network check, WMI cmdlets on PowerShell 7, `-WhatIf` not honoured, unguarded disk check) and the missing test suite as critical; wrote the onboarding plan.
