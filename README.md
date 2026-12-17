# OZO Windows Support Doctor Installation and Usage
## Description
OZO Windows Support Doctor is a Windows PowerShell script for the people who support Windows computers. It runs a series of routine maintenance tasks on the local computer and, when you ask, restarts it. In this order, it:

* Checks free disk space, and warns when the system drive has less than 20 GB or 10% free, or another fixed drive less than 5 GB or 10% free
* Repairs the Windows component store (DISM RestoreHealth), which SFC repairs system files from
* Scans and repairs system files with the System File Checker (`sfc /scannow`)
* Flushes the DNS cache
* Disables and re-enables each active physical network adapter (never a virtual one, and not in a Remote Desktop session)
* Refreshes Group Policy (domain-joined computers only)
* Installs all pending Windows updates
* Checks whether a restart is pending
* Restarts the computer, when you use the `Reboot` parameter

A task that fails doesn't stop the tasks after it.

## Screenshot
<img src="ozo-windows-support-doctor.png" width="600" alt="Windows Terminal running ozo-windows-support-doctor.ps1 in an Administrator Windows PowerShell tab. In order, the script reports that drive C: has 82.07 GB free of 126.53 GB, repairs Windows with DISM and then SFC (which finds no integrity violations), flushes the DNS cache, renews the Ethernet adapter's DHCP address and disables and re-enables it, refreshes Group Policy, finds no pending Windows updates, notes file operations waiting for a restart that it doesn't count as a pending reboot, detects no pending reboot, and finishes.">

The screenshot shows version 1.1.0 on a test computer. Every task succeeds, there are no Windows updates to install and no restart is pending, so the script exits with 0 (the exit code isn't shown). The line about `PendingFileRenameOperations` is information only: ordinary installers often leave file operations waiting for a restart, so the script doesn't count them as a pending reboot.

## Prerequisites
This script requires Windows PowerShell 5.1 and four PowerShell modules from the [PowerShell Gallery](https://learn.microsoft.com/en-us/powershell/scripting/gallery/overview?view=powershell-5.1): `OZO` (version 1.10.0 or later), `OZOFiles` (version 1.3.0 or later), `OZOLogger` and `PSWindowsUpdate`. If `OZO`, `OZOFiles` or `OZOLogger` is missing, or `OZO` or `OZOFiles` is older than that, the script doesn't start.

The script uses only version 2.2.1.5 of `PSWindowsUpdate`, and only when it's installed for all users (in `Program Files\WindowsPowerShell\Modules`) with every code file signed by its publisher. Without it, the other tasks still run, but no updates are installed and the script exits with 1.

The script doesn't check the signatures of `OZO`, `OZOFiles` or `OZOLogger`, and it runs them with Administrator rights. Install them for all users, as below, and don't keep other copies in your own module folder (`Documents\WindowsPowerShell\Modules`): Windows PowerShell searches it first, and anything running as you can change it without Administrator rights. To check the copies you installed, follow each module's verified-upgrade procedure: the [OZO verified-upgrade procedure](https://github.com/onezeroone-dev/OZO-PowerShell-Module/blob/main/Documentation/Verified-Upgrade.md), the [OZOFiles verified-upgrade procedure](https://github.com/onezeroone-dev/OZOFiles-PowerShell-Module/blob/main/Documentation/Verified-Upgrade.md) and the [OZOLogger verified-upgrade procedure](https://github.com/onezeroone-dev/OZOLogger-PowerShell-Module/blob/main/Documentation/Verified-Upgrade.md).

Ensure your system is configured for the PowerShell Gallery, then run the following in an _Administrator_ PowerShell. On a computer where the PowerShell Gallery isn't trusted yet, which is the default, each command asks you to confirm installing from an untrusted repository.

```powershell
Install-Module OZO -MinimumVersion 1.10.0 -Repository PSGallery -Scope AllUsers
Install-Module OZOFiles -MinimumVersion 1.3.0 -Repository PSGallery -Scope AllUsers
Install-Module OZOLogger -Repository PSGallery -Scope AllUsers
Install-Module PSWindowsUpdate -RequiredVersion 2.2.1.5 -Repository PSGallery -Scope AllUsers
```

## Installation
This script is published to the [PowerShell Gallery](https://learn.microsoft.com/en-us/powershell/scripting/gallery/overview?view=powershell-5.1). Ensure your system is configured for the PowerShell Gallery, then run the following in an _Administrator_ PowerShell:

```powershell
Install-Script ozo-windows-support-doctor -Repository PSGallery -Scope AllUsers
```

## Usage
Run the maintenance tasks, and get a recommendation to restart when one is pending:

```powershell
ozo-windows-support-doctor
```

Run the maintenance tasks, then restart the computer:

```powershell
ozo-windows-support-doctor -Reboot
```

See what the script would change, and which Windows updates it would install, without changing anything:

```powershell
ozo-windows-support-doctor -WhatIf
```

## Parameters
|Parameter|Description|
|---------|-----------|
|`Reboot`|Restarts the computer after the maintenance tasks finish, whether or not a restart is pending.|
|`SkipNetworkAdapterReset`|Leaves the network adapters alone.|
|`WhatIf`|Shows what the script would change, without changing anything. The script still reads the computer's state and logs its messages.|
|`Confirm`|Prompts you for confirmation before each maintenance task that changes the computer.|

## Exit codes
|Code|Meaning|
|----|-------|
|`0`|Every task succeeded or was skipped, and no restart is pending (or `Reboot` was used). Low disk space is only a warning.|
|`1`|A task failed, the restart couldn't be started, or the script refused to run because the session isn't interactive. The update task fails when the Windows Update catalog can't be reached, or when `PSWindowsUpdate` 2.2.1.5 is missing, isn't installed for all users, or fails its signature check.|
|`3010`|No task failed, and a restart is pending, but `Reboot` wasn't used.|

## Logging
When the [One Zero One Windows event log provider](https://github.com/onezeroone-dev/OZO-Windows-Event-Log-Provider-Setup/blob/main/README.md) is available, messages are written to Applications and Services > One Zero One > Operational. Otherwise, messages are written to the Microsoft > Windows > PowerShell > Operational provider with event ID 4100.

Messages stay on the computer, in the Windows event log. They include drive letters and free space, network adapter names, the titles of Windows updates and any error messages; Windows also records the computer name with each event.

## Notes
Run this script in an interactive _Administrator_ Windows PowerShell session. In a session that isn't interactive, such as a scheduled task that runs whether or not anyone is logged on, or a PowerShell Direct session, it refuses to run and exits with 1. From 32-bit PowerShell on 64-bit Windows, it runs itself again in 64-bit Windows PowerShell and exits with that run's exit code.

Anything that starts the script from 32-bit PowerShell, such as a 32-bit deployment agent, should pass `-ExecutionPolicy` (for example `-ExecutionPolicy Bypass`). 32-bit Windows PowerShell has its own execution policy, which is often unset on client computers and so is Restricted, even where 64-bit Windows PowerShell allows scripts; without the parameter, the script can't start at all. The script passes `-ExecutionPolicy Bypass` to its 64-bit run itself. Where Group Policy sets the execution policy, it takes precedence over `-ExecutionPolicy`, so the script runs only if that policy allows it.

A run can take a long time. On a test computer, DISM took 13 to 20 minutes, and a run that installed four updates, including a cumulative update, took 47 minutes.

## Testing
The unit tests need Pester 5.5 or later, and the development copies of the `OZO` and `OZOFiles` modules: clone [OZO-PowerShell-Module](https://github.com/onezeroone-dev/OZO-PowerShell-Module) and [OZOFiles-PowerShell-Module](https://github.com/onezeroone-dev/OZOFiles-PowerShell-Module) next to this repository, and check out their `development` branches. The tests never use installed copies of these modules. They use fakes for everything that would change the computer, and refuse to run elevated. Run them in a Windows PowerShell 5.1 session that isn't elevated, from the repository root:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1
```

## Change log
The changes in each version are listed in the [change log](CHANGELOG.md).

## License
Copyright (C) 2025-2026 Andy Lievertz.

This script is free software, released under the [GNU General Public License, version 2 only (GPL-2.0-only)](LICENSE). It comes with no warranty, to the extent permitted by law; see sections 11 and 12 of the licence.

## Third-party software
The script installs Windows updates with the [PSWindowsUpdate](https://github.com/mgajda83/PSWindowsUpdate) module by Michal Gajda, version 2.2.1.5. PSWindowsUpdate isn't included with this script: you install it yourself from the PowerShell Gallery (see [Prerequisites](#prerequisites)), and it comes under its own licence, the [MIT License](https://github.com/mgajda83/PSWindowsUpdate/blob/main/LICENSE), not under this project's licence. This project isn't affiliated with or endorsed by its author.

## Trademarks
Microsoft, PowerShell, Windows and Windows Update are trademarks of the Microsoft group of companies. Claude and Claude Code are trademarks of Anthropic. This project isn't affiliated with, sponsored by or endorsed by either company; their names are used only to identify the software that the script works with or was built with.

## Acknowledgements
Special thanks to my employer, [Sonic Healthcare USA](https://sonichealthcareusa.com), who supports the growth of my PowerShell skillset and enables me to contribute portions of my work product to the PowerShell community.

This project was developed with Claude (Anthropic) through Claude Code, working as a consultant alongside the agents Pshelly (PowerShell code review, the 1.1.0 rewrite, unit tests and lab testing), PaulBlart (security reviews), Linny (maintenance order, pending-restart signals and disk space thresholds), Contesta (test audit and mutation testing), Lawra (licensing review and security policy) and Commela (comments and documentation). The consultant and the agents are all Claude, run with different instructions. The maintainer, Andy Lievertz, directed and reviewed all of this work and remains responsible for it.
