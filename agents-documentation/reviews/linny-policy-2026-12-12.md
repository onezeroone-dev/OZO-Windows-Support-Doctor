# Linny: operational policy review, 2026-12-12

Scope: the plan's questions for Linny (maintenance order, adapter cycling,
`gpupdate /force`, pending-reboot signals, disk threshold, reboot
behaviour), asked by the consultant. Read-only: nothing was run. Script read
at version 1.0.0 on `development`, including the branch's
`CheckDiskFreeSpace` and `CheckPendingReboot`.

Labels: **Verified** (read in the code, or stated on the cited Microsoft
page) · **Inferred** (reasoned, not tested) · **Hypothesis** (needs a test).

## 1. Order, adapter cycling, gpupdate

### DISM before SFC

**Recommendation: swap them. Run `Repair-WindowsImage -Online -RestoreHealth`
first, then `sfc /scannow`.** SFC repairs system files *from* the component
store; DISM repairs the component store. With SFC first, a corrupt store
means SFC can't fix what it finds, and you have to run it again anyway.

- Confidence: **Verified**. Microsoft's SFC article: "You should run DISM
  prior to running the System File Checker", because "DISM provides the
  files required to repair your corrupted files".
- Today's order (`ozo-windows-support-doctor.ps1:55-56`) is SFC then DISM.
- Also: check for a pending reboot **before** the repairs. If Component
  Based Servicing already has a reboot pending, DISM RestoreHealth often
  refuses or does little until the restart (**Inferred**); log that and
  recommend the reboot first rather than spending 20 minutes.
- DISM pulls from Windows Update unless a Group Policy repair source is set
  (`-Source`, `-LimitAccess`; **Verified**, Repair-WindowsImage page). On a
  WSUS-only network without that policy it may fail to find sources; log
  the cmdlet's result (`ImageHealthState`, `RestartNeeded`) rather than a
  blanket "Repaired". **Inferred**.
- SFC exit code isn't checked (`:101`); its real result is in
  `%windir%\Logs\CBS\CBS.log`. Already in KNOWLEDGE.md.

### Cycling every active adapter

**Recommendation: don't cycle adapters by default. Make it opt-in
(`-ResetNetwork` or similar), skip it entirely in a remote session, and never
touch virtual, VPN or Hyper-V switch adapters.** Keep today's behaviour
available behind the switch for backwards compatibility; whether the
default changes is the human's call.

- Over RDP, PowerShell remoting, a remote-support tool (Quick Assist,
  ScreenConnect, TeamViewer) or a VPN, disabling the adapter cuts off the
  technician mid-script. If `Enable-NetAdapter` then fails, the machine is
  offline until someone walks up to it. **Inferred** (the code at
  `:158-190` disables every `Up` adapter with no exclusion).
- On a Hyper-V host, the "Up" list includes `vEthernet` adapters; cycling
  the host's external-switch vNIC drops every VM's host networking too.
  **Inferred**.
- `RenewDHCPLease()` (`:170`) followed by disable/enable is redundant: the
  re-enable does a fresh DHCP exchange. The renew is the gentler fix and
  usually enough. **Inferred**.
- Detecting a remote session (any one is enough to skip): `$env:SESSIONNAME`
  starts with `RDP-`; `[System.Windows.Forms.SystemInformation]::TerminalServerSession`
  is true; `$PSSenderInfo` is set (PowerShell remoting). Remote-support
  tools usually run in the console session and can't be detected reliably,
  so the opt-in switch matters more than detection. **Inferred**.
- A gentler sequence that fixes most "network is weird" tickets without a
  link drop: `Clear-DnsClientCache`, `ipconfig /renew` per DHCP adapter,
  `ipconfig /registerdns` on domain machines. Reserve
  `Restart-NetAdapter` for the opt-in path, one named physical adapter at
  a time. **Inferred**.

### gpupdate /force

**Recommendation: acceptable for a helpdesk run, but prefer
`gpupdate /target:computer /force` (the script only means computer policy:
its log says "Refreshing computer policy") and add `/wait:` with a bound.**

- `/force` "reapplies all policy settings", where the default applies only
  changed ones; `/wait` defaults to 600 seconds. **Verified** (gpupdate
  reference).
- Without `/target`, it also refreshes **user** policy for the elevated
  admin account running the script, not the end user's. That's wasted
  time and can mislead. **Inferred**.
- At scale, `/force` across many machines loads the DCs and SYSVOL; for an
  interactive one-machine tool that's fine. **Inferred**.
- Its exit code isn't checked (`:199`). Already in KNOWLEDGE.md.

## 2. Pending-reboot signals

**Recommendation: treat these as strong, and report each by name.**

| Signal | Trust | Notes |
|---|---|---|
| `HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending` (key exists) | Strong | Servicing stack needs a restart. Undocumented key, but universally relied on. **Inferred** |
| Windows Update API `(New-Object -ComObject Microsoft.Update.SystemInfo).RebootRequired` | Strong, documented | "Whether a system restart is required to complete the installation or uninstallation of one or more updates." **Verified** (ISystemInformation::RebootRequired). Prefer it to the registry key below |
| `HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired` (key exists) | Strong | Same fact as the API, undocumented. Keep as a fallback. **Inferred** |
| `PendingFileRenameOperations` (Session Manager, REG_MULTI_SZ) | **Weak alone** | See below |
| Computer rename pending (`HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName` `ComputerName` differs from `...\ComputerName\ComputerName`) | Strong | Worth adding. **Inferred** |
| ConfigMgr client, if installed: `Invoke-CimMethod -Namespace root\ccm\ClientSDK -ClassName CCM_ClientUtilities -MethodName DetermineIfRebootPending` | Strong | Only where the ConfigMgr client exists; skip silently otherwise. **Inferred** |
| PSWindowsUpdate's own result (`Install-WindowsUpdate` output's `RebootRequired`, or `Get-WURebootStatus`) | Strong for this run | The script already uses the module. **Inferred** (module docs not checked) |

**PendingFileRenameOperations is too noisy on its own.** It records any
`MoveFileEx(..., MOVEFILE_DELAY_UNTIL_REBOOT)` rename or delete
(**Verified**, MoveFileEx remarks). Installers, antivirus, drivers, even
temp-file cleanup register entries, often deletions of files in `\Temp\`,
and some machines carry entries for weeks. A reboot does clear them, but
"pending reboot" on every such machine trains technicians to ignore the
warning. **Inferred**.

- Recommendation: report it as **"Information: N file operations are
  waiting for a restart"**, not as "pending reboot". Count it as a pending
  reboot only if it's the sole signal **and** an entry is outside a temp
  folder; or simply never count it. My preference is never: it's the
  simplest rule, and the strong signals cover updates.
- Also fix: the value can exist but be empty, so test `.Count -gt 0`, not
  `-ne $null` (`:258`). **Inferred**.

## 3. Disk free-space threshold

**Recommendation: warn on whichever comes first, a percentage or an
absolute floor, with a stricter floor for the system drive.**

- System drive (`$env:SystemDrive`): warn under **20 GB** free *or* under
  10%. A Windows feature update needs roughly that much working space, and
  cumulative updates, DISM RestoreHealth and the component store all grow
  on C:. On a 128 GB laptop, 10% is 12.8 GB, too little for a feature
  update; on a 2 TB data disk, 10% is 200 GB, needlessly alarming.
  **Inferred** (figure from experience; Microsoft states install
  requirements per release, check the current one before fixing a number).
- Other fixed drives: warn under 10% *or* under **5 GB**.
- Optional critical level: under 5% or 5 GB on C:, say so plainly before
  running DISM and Windows Update, which may fail outright. **Inferred**.
- Make the numbers named constants (or parameters) so they're easy to
  change; log GB and percent as now.
- Guard `Size` 0 or null (`:132`, already in KNOWLEDGE.md as a Hypothesis):
  skip and log, don't divide.

## 4. Should a pending reboot change `-Reboot` or the exit code?

**Recommendation: yes for the exit code, no for `-Reboot`'s meaning.**

- **Exit code:** exit **3010** when a strong signal (section 2) says a
  restart is pending and the script didn't restart; 0 when nothing is
  pending; 1 on failure. This is the OZO convention and the code tools
  treat as "success, restart needed". **Verified** (house rule) /
  **Inferred** (tool mapping). Today the script always exits 0. That
  changes output for existing callers, so it needs the human's agreement,
  but it's an exit code an interactive helpdesk user never sees, and I'd
  call the risk low.
- **`-Reboot`:** keep it as "restart at the end, whatever was found". Don't
  make it conditional by default; a technician who typed `-Reboot` wants a
  restart, and a fresh boot is part of the cure. If wanted, add a separate
  opt-in, for example `-RebootIfPending`.
- **Without `-Reboot` and with a pending reboot:** make the closing message
  a clear prompt, not a quiet Information line: "A restart is required to
  finish: <signals>. Restart now? [Y/N]". The script already insists on an
  interactive session, so asking is fair; `ShouldProcess` with
  `ConfirmImpact High` gives this for free and honours `-Confirm:$false`.
  **Inferred**.
- **Restart mechanics:** `Restart-Computer -Force` (`:280`) closes the
  user's apps without warning. For a helpdesk tool run while the user
  watches, prefer `shutdown.exe /r /t 60 /d p:2:4 /c "Support maintenance finished; restarting in 60 seconds. Save your work."`
  (`/t` > 0 implies `/f`; `shutdown /a` cancels; `p:2:4` = Operating
  System: Reconfiguration (Planned)). **Verified** (shutdown reference).
  Over a remote session, warn the technician that they'll be
  disconnected.

## Out of scope, noticed in passing

- `Install-WindowsUpdate -AcceptAll` (`:221`) installs **every** offered
  update, including drivers and optional or preview updates, and ignores
  WSUS or Windows Update for Business deferrals the organisation may rely
  on. **Inferred**. Consider `-NotCategory Drivers` and leaving feature
  updates to the update policy; a question for Dinny (endpoints) and the
  human.
- The reachability check against `catalog.update.microsoft.com` on port 80
  (`:214`) is wrong for WSUS-managed machines, and always passes anyway
  (already in KNOWLEDGE.md).
- PSWindowsUpdate is a third-party Gallery module that runs as admin: a
  supply-chain question for PaulBlart, already noted in the plan.

## Sources

- SFC/DISM order: https://support.microsoft.com/en-us/topic/use-the-system-file-checker-tool-to-repair-missing-or-corrupted-system-files-79aa86cb-ca52-166a-92a3-966e85d4094e
- Repair-WindowsImage: https://learn.microsoft.com/en-us/powershell/module/dism/repair-windowsimage
- gpupdate: https://learn.microsoft.com/en-us/windows-server/administration/windows-commands/gpupdate
- MoveFileEx and PendingFileRenameOperations: https://learn.microsoft.com/en-us/windows/win32/api/winbase/nf-winbase-movefileexa
- ISystemInformation::RebootRequired: https://learn.microsoft.com/en-us/windows/win32/api/wuapi/nf-wuapi-isysteminformation-get_rebootrequired
- shutdown: https://learn.microsoft.com/en-us/windows-server/administration/windows-commands/shutdown

## Not checked

- The CBS and WU `RebootRequired` registry keys, the computer-rename keys and
  `CCM_ClientUtilities` are undocumented or from memory: confirm on the lab
  client.
- The 20 GB figure against the current Windows 11 feature-update
  requirements.
- PSWindowsUpdate's `RebootRequired` output and `-NotCategory` parameter.
- Nothing was run.
