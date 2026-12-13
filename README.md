# OZO Windows Support Doctor Installation and Usage
## Description
Performs a series of simple Windows maintenance tasks and [optionally] reboots the computer, in this order:
* Checks free disk space, and warns when the system drive has less than 20 GB or 10% free, or another fixed drive less than 5 GB or 10% free
* Executes a DISM Restore Health, which repairs the component store that SFC repairs from
* Runs SFC "scannow"
* Flushes the DNS cache
* Cycles the active physical network adapters (never virtual ones, and not in a Remote Desktop session)
* Refreshes Group Policy (domain-joined systems)
* Installs all pending Windows Updates
* Checks whether a restart is pending
* [Optional\] reboots the computer

## Screenshot
<img src="ozo-windows-support-doctor.png" width="600">

## Prerequisites
This script requires Windows PowerShell 5.1 and the `OZOLogger` and `PSWindowsUpdate` PowerShell modules which are available in [PowerShell Gallery](https://learn.microsoft.com/en-us/powershell/scripting/gallery/overview?view=powershell-5.1). The script uses only version 2.2.1.5 of `PSWindowsUpdate`, only when it is installed for all users (in `Program Files\WindowsPowerShell\Modules`), and checks that its files are signed by its publisher; without it, the other tasks still run, but no updates are installed and the script exits with 1. Ensure your system is configured for this repository then execute the following in an _Administrator_ PowerShell:

```powershell
Install-Module OZOLogger -Repository PSGallery -Scope AllUsers
Install-Module PSWindowsUpdate -RequiredVersion 2.2.1.5 -Repository PSGallery -Scope AllUsers
```

## Installation
This script is published to [PowerShell Gallery](https://learn.microsoft.com/en-us/powershell/scripting/gallery/overview?view=powershell-5.1). Ensure your system is configured for this repository then execute the following in an _Administrator_ PowerShell:

```powershell
Install-Script ozo-windows-support-doctor -Repository PSGallery -Scope AllUsers
```

## Usage
```powershell
ozo-windows-support-doctor
```

## Parameters
|Parameter|Description|
|---------|-----------|
|`Reboot`|Reboots the computer after performing the maintenance tasks.|
|`SkipNetworkAdapterReset`|Leaves the network adapters alone.|
|`WhatIf`|Shows what the script would change, without changing anything.|
|`Confirm`|Prompts for confirmation before each task that changes the computer.|

## Exit codes
|Code|Meaning|
|----|-------|
|`0`|Every task succeeded, or was skipped. Low disk space is only a warning.|
|`1`|A task failed (including an unreachable Windows Update catalog or a `PSWindowsUpdate` 2.2.1.5 that is missing or not installed for all users), the restart failed, or the script refused to run.|
|`3010`|No task failed, and a restart is pending, but `Reboot` wasn't given.|

## Logging
When the [One Zero One Windows event log provider](https://github.com/onezeroone-dev/OZO-Windows-Event-Log-Provider-Setup/blob/main/README.md) is available, messages are written to Applications and Services > One Zero One > Operational. Otherwise, messages are written to the Microsoft > Windows > PowerShell > Operational provider with event ID 4100.

## Notes
Run this script in an _Administrator_ PowerShell.

## Testing
The unit tests need Pester 5.5 or later. They use fakes for everything that would change the computer, and refuse to run elevated. Run them in a Windows PowerShell 5.1 session that isn't elevated, from the repository root:

```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\Tests\Invoke-UnitTests.ps1
```


## Acknowledgements
Special thanks to my employer, [Sonic Healthcare USA](https://sonichealthcareusa.com), who supports the growth of my PowerShell skillset and enables me to contribute portions of my work product to the PowerShell community.
