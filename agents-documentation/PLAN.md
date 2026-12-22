# Plan

## Goal

Each maintenance task does what it says, reports honest success or failure,
can't take the machine offline or reboot it unexpectedly, honours `-WhatIf`,
and is covered by an automated suite (unit tests with mocks anywhere;
machine-changing runs only on the lab client VM). The branch's new health
checks are reviewed, tested, documented and released. Existing callers keep
working (script name, `-Reboot`, task order and logging).

## Milestones

Legend: `[x]` done · `[~]` in progress · `[ ]` pending · `[-]` dropped

- [x] **M1: Understand the project**: onboarding read done 2026-12-04; open
  questions settled 2026-12-12 (D3-D5). Plan: [plans/ozo-windows-support-doctor-onboarding-plan-1.md](plans/ozo-windows-support-doctor-onboarding-plan-1.md), section (a)
- [x] **M2: Initial code review**: Pshelly's review, branch methods first,
  grouped must fix / should fix / consider. Plan section (b). Done 2026-12-12:
  [reviews/m2-code-review-2026-12-12.md](reviews/m2-code-review-2026-12-12.md),
  PaulBlart's security review and Linny's policy answers in `reviews/`; scope D5
- [x] **M3: Comments and documentation pass with Commela**: done 2026-12-13 (help block, comments, README, Lawra's licence texts, credits; screenshot replacement waits for the lab run). Plan section (c)
- [~] **M4: Automated test suite**: Pester unit suite since 1.1.0 (2026-12-12), 183 tests; Contesta's re-audit green and sound (2026-12-13). Still to do: the lab run. Plan section (d)
- [~] **M5: Windows health maintenance tasks (branch
  `feature/windows-health-maintenance-tasks`)**: `CheckDiskFreeSpace` and
  `CheckPendingReboot` written by the human; review fixes, tests, README,
  CHANGELOG and version 1.1.0 done (2026-12-12/13); release still to do. Plan section (e)

## Plan variants

| Plan file | Status | Notes |
|---|---|---|
| `plans/ozo-windows-support-doctor-onboarding-plan-1.md` | Done 2026-12-13 | Written by Pshelly 2026-12-04; approved by the human 2026-12-12 (D3) |
