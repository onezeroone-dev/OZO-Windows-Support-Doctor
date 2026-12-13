# Status: resume here

Last handoff: 2026-12-13

**1.1.0 on `development` is code- and docs-complete, waiting for a lab run,
then release.** The human asked the consultant to work independently (D3),
deciding questions and flagging them for review, favouring fixing now. On
2026-12-13: Pshelly made the D7 fixes (PSWindowsUpdate only from the
all-users module folder with no links in its path; README install lines with
`-Repository PSGallery -Scope AllUsers`) and closed Contesta's findings 1-14.
Contesta's re-audit: **green and sound**, 182/182
(`reviews/contesta-audit-2-2026-12-13.md`); Pshelly then closed its small
findings (now 183 passing, File 17, Functions 109, Script 57) and fixed three
log wordings. Lawra wrote `SECURITY.md` and the licence texts; Commela did the
M3 docs pass (help block, comments, README, credits, Lawra's texts).

## Blocker

None.

## Next steps

1. **Lab run (the human allowed the AD lab, 2026-12-13).** The AD lab was being
   rebuilt from 2026-12-13 by the OZO Lab session; check
   `claude/global-projects/ozo-lab/STATUS.md` or ask that session it's usable.
   Pshelly (with Linny if useful), on the Windows 11 client, elevated:
   install PSWindowsUpdate 2.2.1.5 for all users and confirm the script loads
   it through the new path; whether SFC exits non-zero after a successful
   repair (would be a false exit 1, D6); M59 (whether the real modules lose
   the exit code without `$Host.SetShouldExit`); exit codes 0/1/3010 for real;
   the shape of PSWindowsUpdate's result objects. KNOWLEDGE.md "Not verified"
   has the full list. **Take a new screenshot** of a 1.1.0 run there: the
   current png shows 1.0.0 and the human's Windows user name and lab adapter
   names (consultant decided: replace, don't publish them).
2. Fix anything the lab finds (test first), then Commela updates the
   screenshot alt text and caption, and Lawra gives the credits and her texts
   a quick visual check (Commela asked her to).
3. **Contesta** runs the final suite (her run is the one reported).
4. Ask the human, then `merge-release` (public: tag v1.1.0); the human
   publishes with OZO-Publish-PowerShell 2.0.0; the consultant verifies. The
   old branch `feature/windows-health-maintenance-tasks` is the human's to
   delete.

## Done but unverified

- Everything runs against mocks and a stub PSWindowsUpdate; no real run yet.
- A `ModuleBase` given as an 8.3 short path (`PROGRA~1`) would be rejected
  (fails closed); Inferred rare.

## Open questions (for the human to review)

DECISIONS.md D5-D7 ("For the human to review"), above all: exit codes
0/1/3010 (were always 0); DISM before SFC; physical adapters only and the RDP
skip; PSWindowsUpdate accepted only for all users (a current-user copy now
fails the update task); `-AcceptAll` scope unchanged (L1) and OZOLogger
unpinned (R2-L2), both listed as accepted risks in `SECURITY.md`, which only
the human can accept (remove the bullet if either gets fixed instead);
copyright start year 2025 (first commit 2025-07-12; earlier if it was
published before that).
