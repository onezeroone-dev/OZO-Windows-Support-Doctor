# Decisions

Append-only. Newest at the bottom. To change a decision, add a new entry that
supersedes the old one, and note that in the old entry.

## D1: Work on branch feature/windows-health-maintenance-tasks for onboarding (2026-12-04)

- **Decision:** Onboarding work (agents-documentation and the CLAUDE.md
  pointer) is done on the existing `feature/windows-health-maintenance-tasks`
  branch, alongside the human's in-progress health-check work. Decided by
  the human, 2026-12-04.
- **Alternatives:** onboarding on `main` or a separate branch, keeping the
  feature branch purely for the new checks.
- **Why:** the branch is where active work is happening, and the human
  squash-merges it into `main`, so the docs arrive with the feature.
- **Revisit if:** the human wants the docs merged before the feature is
  finished.

## D2: Work on `development` (2026-12-12, consultant)

- **Decision:** `development` was created from the tip of
  `feature/windows-health-maintenance-tasks` (v1.0.0 plus the two new checks
  and the agent docs) and is now the working branch, as in every OZO repo.
  Supersedes D1. The feature branch is left as it is, for the human to delete.
- **Why:** `knowledge/git-workflow.md`; `merge-release` works from
  `development`.

## D3: Plan approved; independent cycle (2026-12-12, the human)

- **Decision:** the human approved plan variant 1 and asked the consultant to
  bring the script up to standard independently, deciding questions and
  flagging them for later review. Entries marked **For the human to review**
  are the consultant's calls on the human's behalf. The cycle follows the
  sibling scripts: Pshelly, Contesta, PaulBlart, Commela and Lawra, then
  `merge-release`.

## D4: Windows PowerShell 5.1 only (2026-12-12, consultant)

- **Decision:** `#Requires -Version 5.1` and `#Requires -PSEdition Desktop`;
  CIM instead of WMI cmdlets. Must still parse in PowerShell 7.
- **Why:** matches OZO-Windows-Event-Log-Provider-Setup D4; the WMI objects'
  methods don't survive PowerShell 7's compatibility proxy anyway (M2 review).

## D5: Fix scope and behaviour after the M2, security and policy reviews (2026-12-12, consultant; for the human to review)

Reviews: `reviews/m2-code-review-2026-12-12.md` (Pshelly),
`reviews/security-review-2026-12-12.md` (PaulBlart),
`reviews/linny-policy-2026-12-12.md` (Linny).

- **Scope:** all must fix (MF1-MF7) and should fix (SF1-SF13; SF14 goes to
  Commela), PaulBlart's M1, L2 and L3. Pshelly decides the consider items;
  any that changes what operators see comes back to the consultant. Every
  bug fix gets a test that fails on the old code. Structure: plain functions
  like OZO-Windows-Event-Log-Provider-Setup, same file name, same `-Reboot`.
- **Exit codes** (were always 0): 1 when any task fails (an unreachable
  update source counts; low disk space doesn't); otherwise 3010 when a
  trustworthy signal says a restart is pending and `-Reboot` wasn't given;
  otherwise 0. **For the human to review:** a console operator sees no
  difference; a wrapper that tested for 0 would now see 1 or 3010.
- **Pending-reboot signals** (Linny): counted are the CBS `RebootPending`
  key, the Windows Update API (`Microsoft.Update.SystemInfo`
  `RebootRequired`) and a pending computer rename. `PendingFileRenameOperations`
  is logged as Information and not counted (too noisy alone). `-Reboot`
  stays unconditional. The closing "recommend rebooting" line appears only
  when a restart is pending.
- **Task order:** DISM `RestoreHealth` now runs before SFC, as Microsoft
  advises (Linny, Verified). **For the human to review:** the plan listed
  task order as something to keep; the order isn't an interface, and the
  repair is more effective this way.
- **Network adapters:** still cycled by default, but only physical adapters
  (`Get-NetAdapter -Physical`), never Hyper-V vEthernet, VPN or other
  virtual adapters (a run on a Hyper-V host would cut off its VMs). In a
  Remote Desktop session (`SESSIONNAME` starting `RDP-`) the reset is
  skipped with a Warning, because a failed re-enable would strand the
  machine. New opt-out switch `-SkipNetworkAdapterReset`. MF5 (DHCP renew
  on the wrong adapter) fixed. **For the human to review.**
- **`-WhatIf`** honoured by every state-changing task; `ConfirmImpact`
  Medium, so nothing starts prompting.
- **PSWindowsUpdate** (PaulBlart M1): checked before use: version pinned
  (2.2.1.5, the current release) and the files' Authenticode signer
  thumbprint (`44F9A4D2BB68267E25C23A70F7DE78C112785BC3`) verified; a
  missing module or failed check fails the update task (exit 1) with the
  reason, and the other tasks still run. **For the human to review:** before,
  a missing module stopped the whole script at `#Requires`; a new
  PSWindowsUpdate release needs a release of this script to raise the pin.
- **`-AcceptAll` scope** unchanged (drivers and optional updates still
  included; WSUS approvals still apply). **For the human to review:** a
  narrower default would change behaviour; an opt-in could come later.
- **gpupdate** unchanged (`/force`), with its exit code now checked.
  `Restart-Computer` stays for `-Reboot` (the operator asked for it at the
  console), and never runs when the script refused to run (MF1).
- **Disk space** (Linny): Warning when the system drive has under 20 GB or
  under 10% free, or another fixed drive under 5 GB or under 10%;
  informational, doesn't change the exit code.
- **Version:** 1.1.0 (new checks, a new opt-out switch, fixes).

## D6: Pshelly's departures from D5, accepted (2026-12-12, consultant; for the human to review)

- The Windows Update `RebootRequired` registry key counts as a fallback when
  the Windows Update API call throws.
- DISM's `RestartNeeded` and an installed update's `RebootRequired` also
  count towards 3010.
- A pending restart without `-Reboot` exits 3010 under `-WhatIf` too: the
  restart is pending whether or not this run changed anything.
- A failed disk query is a Warning (the disk check stays informational).
- Network: a failed disable, or a re-enable that fails twice, fails the task
  (exit 1); an adapter not Up within 60 seconds, or a non-zero DHCP renewal
  result, is a Warning.
- Log text: failure lines carry the error message; new lines
  `These tasks failed: <list>.` and `Detected a pending reboot: <signals>.`
- OZOLogger stays in `#Requires` without a pin (the human's own signed
  module); only PSWindowsUpdate is pinned.
- Not done this cycle: a pending-restart check before the repairs; skipping
  the adapter reset under PowerShell remoting (probably refused already by
  the interactive check, a Hypothesis).
- **Highest-risk assumption, for the lab:** the SFC task fails on any
  non-zero exit code. If SFC returns non-zero after a successful repair,
  operators see a false exit 1. Check on the lab client VM when the human
  asks for a lab run.

## D7: After PaulBlart's second read (2026-12-12, consultant; for the human to review)

From `reviews/security-review-2-2026-12-12.md`.

- **R2-L1, fix this cycle:** PSWindowsUpdate is accepted only from
  `[Environment]::GetFolderPath('ProgramFiles')\WindowsPowerShell\Modules`,
  and only when its folder and parents aren't links; otherwise the update
  task fails with the all-users install command. Test first.
- **R2-L3, fix this cycle:** the README installs OZOLogger and the script
  with `-Scope AllUsers -Repository PSGallery`.
- **L4:** `SECURITY.md` added in the Commela and Lawra pass.
- **R2-L2 (OZOLogger unpinned, D6) and L1 (`-AcceptAll` scope, D5):** left
  for the human to decide.

## D8: After the first lab run (2026-12-13, Pshelly; for the human to review)

From the real run on the AD lab's Windows 11 client (KNOWLEDGE.md, "Verified
in the AD lab").

- **Fixed, test first:** the update search counted every pending update as
  one, because `Get-WindowsUpdate` writes them all as one collection; the log
  said "Found 1 pending Windows updates: ." and `-WhatIf` didn't name the
  updates it would install. The script now unrolls the collection, and keeps
  the last of the result objects `Install-WindowsUpdate` writes per update
  per stage, so a failed update is warned about once, not three times.
  Operators see the corrected log lines; no exit code or flow changed.
  Tests IU6-IU8 (new) and U3 fail on the old code.
- **D6's highest-risk assumption holds:** `sfc /scannow` exited 0 after a
  real repair, so the SFC task keeps failing only on a non-zero exit code.
  Note that SFC's exit code doesn't report what it found
  (`sfc /verifyfile` exits 0 with a violation), so the task can rarely fail;
  parsing SFC's output instead would depend on the display language, so it
  wasn't done.
- **`$Host.SetShouldExit` stays** although the real modules didn't lose the
  exit code without it (M59 equivalent today): it's cheap and guards against
  a module that does.

## D9: The human approves D5-D7 (2026-12-13, the human)

- **Decision:** the human approved every consultant decision made so far
  ("I agree with all of your decisions"): D5, D6 and D7, including exit
  codes 0/1/3010, DISM before SFC, physical adapters only and the RDP skip,
  PSWindowsUpdate only for all users, the two accepted risks in
  `SECURITY.md`, and the copyright start year 2025. D8 came later and is
  still for review.

## D10: The human approves D8 and the 1.1.0 release (2026-12-13, the human)

- **Decision:** the human approved `merge-release` of 1.1.0 together with
  D8 (the log wording after the lab fix). Released as v1.1.0 on 2026-12-13.

## D11: OZO and OZOFiles loaded without a signature check, like OZOLogger (2026-12-16, the human)

- **Context:** 1.1.1 (function consolidation Phase 2) requires OZO 1.10.0
  and OZOFiles 1.3.0 through `#Requires`. Like OZOLogger (D6, R2-L2), they
  load from `PSModulePath` with a minimum version only, no signature check.
- **Decision:** the human accepted this widened risk on 2026-12-16 (relayed
  by the consultant). `SECURITY.md` lists it under "Risks accepted by
  design".
