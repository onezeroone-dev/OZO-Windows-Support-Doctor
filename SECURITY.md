# Security policy

## Supported versions
Only the latest release of OZO Windows Support Doctor on the PowerShell Gallery gets security fixes. A fix comes as a new release there; to get it, run `Update-Script -Name ozo-windows-support-doctor` in an Administrator Windows PowerShell session.

## Reporting a vulnerability
Please report security problems privately, not in a public issue:

- **Preferred:** use GitHub's private vulnerability reporting: on this repository's **Security** tab, select **Report a vulnerability**.
- **Or by email:** alievertz@onezeroone.dev.

Say which release you used, what you found and how to reproduce it. Remove user names, computer names, network adapter names and anything else that identifies people or computers from the logs and screenshots you send. This is a one-person project maintained in spare time: reports are read and answered as soon as possible, but there's no guaranteed response time, and fixes come with no warranty (see [License](README.md#license)).

Problems in the `PSWindowsUpdate`, `OZO`, `OZOFiles` or `OZOLogger` modules themselves belong to those projects; report them there. A way to make this script load a copy of `PSWindowsUpdate` that it should refuse is worth reporting here (see the end of this page).

## Risks accepted by design
Reports about these alone aren't treated as vulnerabilities. The README says more about each.

- **The script installs every pending update that Windows Update offers,** including drivers and optional updates, because it calls `PSWindowsUpdate` with `-AcceptAll`. WSUS or Windows Update for Business approvals still decide what's offered.
- **`Reboot` restarts the computer without asking,** whatever else happened in the run, except when the script refused to run.
- **The script cycles each active physical network adapter,** so the computer briefly loses its network connection. It skips the reset in a Remote Desktop session; use `SkipNetworkAdapterReset` to skip it otherwise.
- **The script loads the One Zero One modules without checking their signatures:** any installed version of `OZOLogger`, `OZO` 1.10.0 or later, and `OZOFiles` 1.3.0 or later (the last two since version 1.1.1). It loads them from whichever module folder Windows PowerShell finds them in first. Only `PSWindowsUpdate` is pinned to one version, required in the all-users folder and checked. Installing them for all users, as the README describes, and checking them with their verified-upgrade procedures reduces this risk; it doesn't remove it.
- **In 32-bit Windows PowerShell on 64-bit Windows, the script runs itself again with `-ExecutionPolicy Bypass`,** for that one process only. An execution policy set by Group Policy still applies.

A way around one of the script's safeguards is still worth reporting, for example: a way to make it load a `PSWindowsUpdate` that isn't version 2.2.1.5, isn't signed by its publisher or isn't installed for all users; a change that the script makes when run with `-WhatIf`; or a way to make it load `OZO`, `OZOFiles` or `OZOLogger` from anywhere other than the module folders in `PSModulePath`.
