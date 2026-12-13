# Agent documentation: OZO Windows Support Doctor

A PowerShell script, published to the PowerShell Gallery as
`ozo-windows-support-doctor` (v1.0.0), that runs a series of routine Windows
maintenance tasks on the local machine: SFC, DISM restore health, DNS cache
flush, network adapter cycling, Group Policy refresh (domain members),
installing all pending Windows Updates, and an optional reboot. Messages go to
the "One Zero One" event log provider through OZOLogger.

These files carry project state between sessions. They're written for an
agent, but they're readable by the operator. They're maintained by the
`handoff` skill.

## Reading order for a new session

1. [STATUS.md](STATUS.md): where things stand and what to do next. Start here.
2. [PLAN.md](PLAN.md): goals and milestones, done and pending.
3. [KNOWLEDGE.md](KNOWLEDGE.md): facts, commands, pitfalls and expertise.
4. [DECISIONS.md](DECISIONS.md): why things are the way they are.
5. [SOURCES.md](SOURCES.md): research references.
6. [LOG.md](LOG.md): session history, if you need more context.

Approved plans are kept in [plans/](plans/), named
`<project>-<subject>-plan-<variant>.md`.

## Other project docs

- [../README.md](../README.md): task list, prerequisites (OZOLogger, PSWindowsUpdate), installation, `-Reboot`, logging.
- [../CHANGELOG.md](../CHANGELOG.md): 1.0.0 (2025-Jul-12) and 1.1.0.
- [../ozo-windows-support-doctor.png](../ozo-windows-support-doctor.png): screenshot used in the README.
- [../LICENSE](../LICENSE): GNU GPL version 2.

## Contributors

Agents who have worked on this project, with their role. Each handoff adds
anyone new. Commela builds the credits in the repo's root README from this
list, so keep it accurate and don't remove past contributors.

- Claude (consultant): onboarding setup and coordination
- Pshelly: PowerShell expert; onboarding plan, M2 review, 1.1.0 rewrite and unit suite; first lab run and the D8 fix
- PaulBlart: security reviews of 1.0.0 and 1.1.0
- Linny: maintenance sequence, pending-reboot signals and disk thresholds
- Contesta: test audit and mutation testing of 1.1.0 (and re-audit)
- Lawra: licensing review and SECURITY.md
- Commela: documentation review (help, README, comments)
