# OZO Windows Support Doctor Change Log

|Date|Version|Comment|
|----|-------|-------|
|2025-Jul-12|1.0.0|Initial release.|
|2026-Dec-13|1.1.0|Adds a free disk space check and a pending restart check. Runs DISM before SFC. Cycles only physical network adapters, skips them in a Remote Desktop session, and adds SkipNetworkAdapterReset. Exits with 1 when a task fails and 3010 when a restart is pending. Uses only PSWindowsUpdate 2.2.1.5, installed for all users and signed by its publisher. Honours WhatIf. Fixes the 32-bit relaunch, the DHCP renewal on the wrong adapter, the update catalog check, and Reboot restarting when the script refused to run.|
|2026-Dec-16|1.1.1|Uses the shared functions of the OZO module (1.10.0 or later) and the OZOFiles module (1.3.0 or later) in place of its own copies, so both modules are now prerequisites. Its tasks, parameters, messages and exit codes are unchanged.|
