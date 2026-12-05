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
