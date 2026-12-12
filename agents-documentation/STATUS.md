# Status: resume here

Last handoff: 2026-12-04

Onboarding, with feature work in progress. The working branch
`feature/windows-health-maintenance-tasks` adds two new health checks to
the script (about 57 lines): `CheckDiskFreeSpace`, run first, which warns
when a fixed disk has under 10% free; and `CheckPendingReboot`, run after
Windows Updates, which logs whether a reboot is pending (Component Based
Servicing, Windows Update, or pending file renames). Neither is in the
README or CHANGELOG yet, and the version is still 1.0.0. Pshelly read the
script and docs, ran PSScriptAnalyzer and wrote the onboarding plan
([plans/ozo-windows-support-doctor-onboarding-plan-1.md](plans/ozo-windows-support-doctor-onboarding-plan-1.md)).
No code or project docs were changed. There is **no automated test suite**
(critical).

## Blocker

None. The plan is a draft awaiting the human's approval.

## Next steps

1. Ask the human to approve (or amend) the plan, and whether the two new
   checks are finished in intent or still being written.
2. M2, code review (Pshelly), plan section (b): review the branch's two new
   methods first (they are what will merge next), then the rest of the
   script. Start with the must-fix candidates in KNOWLEDGE.md.
3. Ask Linny about the maintenance sequence and pending-reboot signals, and
   PaulBlart about running a third-party update module elevated (plan,
   Teammates).
4. M5, finish the branch work: README task list, CHANGELOG entry, version
   bump (1.1.0 suits new, additive checks), with tests for both methods.
5. M4 tests, then M3 with Commela.

## Done but unverified

- The branch's `CheckDiskFreeSpace` and `CheckPendingReboot` have not been
  run or tested by an agent.

## Open questions

- Should a detected pending reboot change anything (for example, reboot
  only when one is pending), or stay informational?
- Is cycling every active network adapter wanted when the script may be run
  over a remote session? See KNOWLEDGE.md.

## Found from another repo (2026-12-12)

While fixing the same pattern in OZO-Windows-Event-Log-Provider-Setup
(its DECISIONS D7), Pshelly read this script's 32-bit-to-64-bit relaunch
(line 89 of `ozo-windows-support-doctor.ps1`) and found, **by reading only (not tested here)**:

- `Start-Process -Wait` without `-PassThru` drops the child's exit code, so
  the parent can't report the child's failure.
- The `powershell.exe` path is built from `$Env:SystemRoot`, which unelevated code can
  redirect (PaulBlart's L2 in that repo); use the Windows API folder paths.
- `-NonInteractive` is always passed, so `-Confirm` can never prompt in the
  child.
- `-WindowStyle Hidden` with `-NoNewWindow` probably hides the shared
  console window (Inferred).
- No parameters are passed on at all, and `$MyInvocation` is used inside a
  class method, so it may not hold the script path (Hypothesis).
- No guard against a relaunch loop.

The fixed, tested version to copy is in
`OZO-Windows-Event-Log-Provider-Setup/ozo-windows-event-log-provider-setup.ps1`
(the relaunch functions, tests R1-R5 and W64a-c). Add a failing test first,
as for any bug fix.
