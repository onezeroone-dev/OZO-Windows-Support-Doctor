# Whole-script tests: run a stubbed copy of the script with a real "powershell.exe -File", as operators and automation do, and check its log, its calls and its exit code.
# Every command that reads or changes the machine is replaced by a stub (Tests\Support\OZOTestSupport.ps1); the copy is in TestDrive and runs unelevated.
# ScriptPath lets the same tests run against another version of the script, for example version 1.0.0, to show which bugs they catch.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', 'ScriptPath', Justification = 'Pester container data; read in BeforeAll.')]
Param (
    [Parameter(Mandatory = $false)][String] $ScriptPath = ""
)

BeforeAll {
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestSupport.ps1")
    $script:Target = $script:OZOScriptPath
    If ([String]::IsNullOrEmpty($ScriptPath) -eq $false) { $script:Target = $ScriptPath }
    # Read each development module's version from its manifest, so the tests follow its releases, and the minimum the script's #Requires asks for, which that version must meet
    $script:DevModuleVersion = @{}
    $script:RequiredModuleMinimum = @{}
    ForEach ($Manifest in $script:OZODevModuleManifest) { $script:DevModuleVersion[[System.IO.Path]::GetFileNameWithoutExtension($Manifest)] = [Version](Import-PowerShellDataFile -LiteralPath $Manifest).ModuleVersion }
    ForEach ($Module in (Get-OZOScriptAst -Path $script:Target).ScriptRequirements.RequiredModules) { $script:RequiredModuleMinimum[$Module.Name] = $Module.Version }
    $script:Copy = New-OZOSandboxCopy -Path $script:Target -Stub $script:OZOStub
    $script:PowerShell32 = Join-Path -Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::SystemX86)) -ChildPath "WindowsPowerShell\v1.0\powershell.exe"

    Function Invoke-OZOSut {
        # Runs the stubbed copy; returns the run (Out, Lines, Code)
        Param ([String[]] $Argument = @(), [Hashtable] $Machine = @{}, [String] $SessionName = "Console", [Hashtable] $Environment = @{}, [String] $PowerShell = "")
        $Parameters = @{ Copy = $script:Copy; Argument = $Argument; Machine = $Machine; SessionName = $SessionName; Environment = $Environment }
        If ($PowerShell -ne "") { $Parameters["PowerShell"] = $PowerShell }
        return (Invoke-OZOChild @Parameters)
    }
    Function Get-OZOIndex {
        # The index of the first line that matches a pattern, or -1
        Param ([String[]] $Lines, [String] $Pattern)
        For ($Index = 0; $Index -lt $Lines.Count; $Index++) { If ($Lines[$Index] -match $Pattern) { return $Index } }
        return -1
    }
}

Describe "A clean run" {
    It "S1 runs every task, DISM before SFC (D5), and exits 0" {
        $Run = Invoke-OZOSut
        $Run.Out | Should -Match "STUBS LOADED" -Because "the canary proves the stubs replaced the real commands"
        $Calls = Get-OZOCallLine -Run $Run
        $Order = @("^Repair-WindowsImage", "^Process sfc\.exe /scannow", "^Clear-DnsClientCache", "^Disable-NetAdapter Ethernet", "^Enable-NetAdapter Ethernet", "^Process gpupdate\.exe /force", "^Test-NetConnection catalog\.update\.microsoft\.com", "^Get-WindowsUpdate")
        $Positions = @($Order | ForEach-Object { Get-OZOIndex -Lines $Calls -Pattern $_ })
        $Positions | Should -Not -Contain -1 -Because ("every task runs; calls were: " + ($Calls -join " | "))
        ($Positions -join ",") | Should -Be ((@($Positions | Sort-Object) -join ","))
        $Run.Out | Should -Match "LOG Information: No pending reboot detected\."
        $Run.Out | Should -Match "LOG Information: Finished OZO Windows Support Doctor\."
        $Run.Code | Should -Be 0
    }
}

Describe "Module prerequisites and exit codes under #Requires (1.1.1)" {
    BeforeAll {
        # A copy without the SetShouldExit guard, to see whether the modules that #Requires loads would lose the exit code by themselves (powershell-pitfalls.md: exit code 0 under #Requires)
        $script:Unguarded = New-OZOSandboxCopy -Path $script:Target -Stub $script:OZOStub
        $Text = [System.IO.File]::ReadAllText($script:Unguarded)
        $script:GuardFound = $Text.Contains('$Host.SetShouldExit($ExitCode)')
        [System.IO.File]::WriteAllText($script:Unguarded, $Text.Replace('$Host.SetShouldExit($ExitCode)', '# guard removed by the test'), [System.Text.Encoding]::ASCII)
    }
    It "XC1 loads the development OZO and OZOFiles through #Requires, never another copy" {
        # The development copies meet the minimums the script's #Requires asks for
        ForEach ($ModuleName in @("OZO", "OZOFiles")) {
            $script:RequiredModuleMinimum[$ModuleName] | Should -Not -BeNullOrEmpty -Because ("the script's #Requires names " + $ModuleName + " with a minimum version")
            $script:DevModuleVersion[$ModuleName] | Should -BeGreaterOrEqual $script:RequiredModuleMinimum[$ModuleName]
        }
        $Run = Invoke-OZOSut
        $Run.Out | Should -Match ("(?m)^STUB MODULE OZO " + [Regex]::Escape([String]$script:DevModuleVersion["OZO"]) + " " + [Regex]::Escape((Join-Path -Path $script:OZODevModuleRoot[0] -ChildPath "OZO")) + "\s*$")
        $Run.Out | Should -Match ("(?m)^STUB MODULE OZOFiles " + [Regex]::Escape([String]$script:DevModuleVersion["OZOFiles"]) + " " + [Regex]::Escape((Join-Path -Path $script:OZODevModuleRoot[1] -ChildPath "OZOFiles")) + "\s*$")
        $Run.Code | Should -Be 0
    }
    It "XC2 a failed task still exits 1, and a pending restart 3010, with the guard in place (<Case>)" -ForEach @(
        @{ Case = "failure"; Machine = @{ SfcExit = 1 }; Expected = 1 },
        @{ Case = "refusal"; Machine = @{ Interactive = $false }; Expected = 1 },
        @{ Case = "restart pending"; Machine = @{ WuReboot = "yes" }; Expected = 3010 }
    ) {
        $Run = Invoke-OZOSut -Machine $Machine
        $Run.Out | Should -Match ("(?m)^STUB MODULE OZOFiles " + [Regex]::Escape([String]$script:DevModuleVersion["OZOFiles"]) + " ")
        $Run.Code | Should -Be $Expected
    }
    It "XC3 without the SetShouldExit guard, a failure still exits 1 and a pending restart 3010: OZO and OZOFiles don't trigger the lost exit code (<Case>)" -ForEach @(
        @{ Case = "failure"; Machine = @{ SfcExit = 1 }; Expected = 1 },
        @{ Case = "restart pending"; Machine = @{ WuReboot = "yes" }; Expected = 3010 }
    ) {
        $script:GuardFound | Should -BeTrue -Because "the test removes the guard line, so it must be there to remove"
        $Run = Invoke-OZOChild -Copy $script:Unguarded -Machine $Machine
        $Run.Out | Should -Match ("(?m)^STUB MODULE OZOFiles " + [Regex]::Escape([String]$script:DevModuleVersion["OZOFiles"]) + " ")
        $Run.Code | Should -Be $Expected
    }
}

Describe "Exit codes and task results (MF7, D5)" {
    It "E1 SFC exiting with 1 is a warning with the exit code, not 'Repaired', and the run exits 1 (SF2)" {
        $Run = Invoke-OZOSut -Machine @{ SfcExit = 1 }
        $Run.Out | Should -Match "LOG Warning: .*SFC.*exit code 1"
        $Run.Out | Should -Not -Match "Repaired Windows \(SFC\)"
        $Run.Code | Should -Be 1
    }
    It "E2 gpupdate exiting with 1 is a warning with the exit code, and the run exits 1 (SF2)" {
        $Run = Invoke-OZOSut -Machine @{ GpupdateExit = 1 }
        $Run.Out | Should -Match "LOG Warning: .*gpupdate.*exit code 1"
        $Run.Out | Should -Not -Match "Refreshed computer policy"
        $Run.Code | Should -Be 1
    }
    It "E3 a DISM failure logs its error, the later tasks still run, and the run exits 1 (SF10)" {
        $Run = Invoke-OZOSut -Machine @{ DismThrows = "boom-dism" }
        $Run.Out | Should -Match "LOG Warning: Unable to repair Windows \(DISM\): boom-dism"
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Process gpupdate\.exe"
        $Run.Code | Should -Be 1
    }
    It "E4 an image that DISM leaves Repairable is a failure, and the run exits 1 (SF3)" {
        $Run = Invoke-OZOSut -Machine @{ DismState = "Repairable" }
        $Run.Out | Should -Match "LOG Warning: .*DISM.*Repairable"
        $Run.Out | Should -Not -Match "Repaired Windows \(DISM\)"
        $Run.Code | Should -Be 1
    }
    It "E5 DISM runs with NoRestart, and its RestartNeeded makes the run exit 3010 without -Reboot (SF3)" {
        $Run = Invoke-OZOSut -Machine @{ DismRestart = $true }
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Repair-WindowsImage NoRestart=True"
        $Run.Out | Should -Match "Recommend rebooting at the next opportunity"
        $Run.Code | Should -Be 3010
    }
    It "E6 the Component Based Servicing key makes the run name it and exit 3010 (D5)" {
        $Run = Invoke-OZOSut -Machine @{ RegistryKeys = @("HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending") }
        $Run.Out | Should -Match "LOG Warning: Detected a pending reboot: Component Based Servicing\."
        $Run.Out | Should -Match "Recommend rebooting at the next opportunity"
        $Run.Code | Should -Be 3010
    }
    It "E7 the Windows Update Agent's RebootRequired makes the run exit 3010 (D5)" {
        $Run = Invoke-OZOSut -Machine @{ WuReboot = "yes" }
        $Run.Out | Should -Match "Detected a pending reboot: Windows Update\."
        $Run.Code | Should -Be 3010
    }
    It "E8 when the Windows Update Agent can't be asked, the Windows Update key counts instead, and the run exits 3010" {
        $Run = Invoke-OZOSut -Machine @{ WuReboot = "throw"; RegistryKeys = @("HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired") }
        $Run.Out | Should -Match "Detected a pending reboot: Windows Update\."
        $Run.Code | Should -Be 3010
    }
    It "E9 a pending computer rename makes the run exit 3010 (D5)" {
        $Run = Invoke-OZOSut -Machine @{ ActiveName = "PC1"; PendingName = "PC2" }
        $Run.Out | Should -Match "Detected a pending reboot: Computer rename\."
        $Run.Code | Should -Be 3010
    }
    It "E10 pending file rename operations alone are logged for information, not counted, and the run exits 0 (D5, SF6)" {
        $Run = Invoke-OZOSut -Machine @{ Pfro = @("\??\C:\Temp\x.tmp", "") }
        $Run.Out | Should -Match "LOG Information: .*PendingFileRenameOperations"
        $Run.Out | Should -Not -Match "Detected a pending reboot"
        $Run.Out | Should -Not -Match "Recommend rebooting"
        $Run.Code | Should -Be 0
    }
    It "E11 the closing reboot recommendation appears only when a restart is pending (D5, C5)" {
        $Run = Invoke-OZOSut
        $Run.Out | Should -Not -Match "Recommend rebooting"
        $Run.Code | Should -Be 0
    }
    It "E12 a failed task outranks a pending restart: exit 1" {
        $Run = Invoke-OZOSut -Machine @{ SfcExit = 2; WuReboot = "yes" }
        $Run.Code | Should -Be 1
    }
    It "E13 -Reboot with a pending restart restarts and exits 0" {
        $Run = Invoke-OZOSut -Argument @("-Reboot") -Machine @{ WuReboot = "yes" }
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -eq "Restart-Computer" }).Count | Should -Be 1
        $Run.Out | Should -Not -Match "Recommend rebooting"
        $Run.Code | Should -Be 0
    }
    It "E14 a restart that fails is logged as an error, and the run exits 1 (SF12)" {
        $Run = Invoke-OZOSut -Argument @("-Reboot") -Machine @{ RestartThrows = $true }
        $Run.Out | Should -Match "LOG Error: Unable to restart the computer: Fake: restart refused\."
        $Run.Code | Should -Be 1
    }
    It "E15 an unexpected exception in one task is logged, the later tasks still run, and the run exits 1 (MF6, MF7)" {
        $Run = Invoke-OZOSut -Machine @{ ThrowIn = "Clear-OZODnsCache" }
        $Run.Out | Should -Match "LOG Error: Unexpected error in the DNS cache task: Fake unexpected failure\."
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Disable-NetAdapter Ethernet"
        $Run.Out | Should -Match "LOG Warning: These tasks failed: DNS cache\."
        $Run.Code | Should -Be 1
    }
    It "E16 names every signal and every failed task, comma-separated" {
        $Run = Invoke-OZOSut -Machine @{ SfcExit = 1; GpupdateExit = 1; WuReboot = "yes"; RegistryKeys = @("HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending") }
        $Run.Out | Should -Match "LOG Warning: Detected a pending reboot: Component Based Servicing, Windows Update\."
        $Run.Out | Should -Match "LOG Warning: These tasks failed: SFC, Group Policy\."
        $Run.Code | Should -Be 1
    }
    It "E17 DISM needing a restart on an image it couldn't repair is a failure: exit 1, not 3010" {
        $Run = Invoke-OZOSut -Machine @{ DismState = "Repairable"; DismRestart = $true }
        $Run.Out | Should -Match "LOG Information: DISM needs a restart to finish the repair\."
        $Run.Out | Should -Match "LOG Warning: These tasks failed: DISM\."
        $Run.Code | Should -Be 1
    }
}

Describe "Error paths: each failure is named, the later tasks still run (Contesta's audit, finding 4)" {
    It "X1 <Case>" -ForEach @(
        @{ Case = "a DNS flush that throws fails the DNS cache task"; Machine = @{ DnsThrows = $true }; Line = "LOG Warning: Unable to flush the DNS cache: Fake DNS failure\."; Failed = "DNS cache"; Later = "^Disable-NetAdapter Ethernet$" },
        @{ Case = "an adapter list that throws fails the network task"; Machine = @{ AdapterListThrows = $true }; Line = "LOG Warning: Unable to list the network adapters: Fake: unable to list the adapters\."; Failed = "Network adapters"; Later = "^Process gpupdate\.exe /force$" },
        @{ Case = "sfc.exe that can't start fails the SFC task"; Machine = @{ ProcessThrows = "sfc.exe" }; Line = "LOG Warning: Unable to repair Windows \(SFC\): .+"; Failed = "SFC"; Later = "^Clear-DnsClientCache$" },
        @{ Case = "gpupdate.exe that can't start fails the Group Policy task"; Machine = @{ ProcessThrows = "gpupdate.exe" }; Line = "LOG Warning: Unable to refresh computer policy: .+"; Failed = "Group Policy"; Later = "^Get-WindowsUpdate" },
        @{ Case = "a domain query that throws fails the Group Policy task, without gpupdate"; Machine = @{ DomainThrows = $true }; Line = "LOG Warning: Unable to determine whether the computer is part of a domain: Fake computer CIM failure\."; Failed = "Group Policy"; Later = "^Get-WindowsUpdate" },
        @{ Case = "an update install that throws fails the update task"; Machine = @{ Updates = @(@{ KB = "KB4"; Title = "w" }); InstallThrows = $true }; Line = "LOG Warning: Unable to install Windows updates: Fake install failure\."; Failed = "Windows updates"; Later = "" }
    ) {
        $Run = Invoke-OZOSut -Machine $Machine
        $Calls = Get-OZOCallLine -Run $Run
        $Run.Out | Should -Match $Line
        $Run.Out | Should -Match ("LOG Warning: These tasks failed: " + [Regex]::Escape($Failed) + "\.")
        If ($Later -ne "") { (Get-OZOIndex -Lines $Calls -Pattern $Later) | Should -BeGreaterOrEqual 0 -Because ("the tasks after it still run; calls were: " + ($Calls -join " | ")) }
        If ($Machine.ContainsKey("DomainThrows")) { @($Calls | Where-Object { $_ -like "Process gpupdate*" }) | Should -BeNullOrEmpty }
        $Run.Out | Should -Match "LOG Information: No pending reboot detected\." -Because "the pending-reboot check, the last task, still runs"
        $Run.Code | Should -Be 1
    }
    It "X2 a DHCP renewal that returns an error is a warning only, and the run exits 0" {
        $Run = Invoke-OZOSut -Machine @{ RenewReturn = 84 }
        $Run.Out | Should -Match "LOG Warning: Unable to renew the IP address of Ethernet \(return value 84\)\."
        (Get-OZOCallLine -Run $Run) | Should -Contain "Enable-NetAdapter Ethernet"
        $Run.Out | Should -Not -Match "These tasks failed"
        $Run.Code | Should -Be 0
    }
}

Describe "Disk free space (MF6, SF11, D5)" {
    It "D1 the system drive under 20 GB free warns even above 10 percent, and the run still exits 0" {
        $Run = Invoke-OZOSut -Machine @{ Disks = @(@{ DeviceID = "C:"; Size = [Int64]100GB; FreeSpace = [Int64]18GB }) }
        $Run.Out | Should -Match "LOG Warning: Drive C: has low free space: 18 GB free of 100 GB \(18%\)\."
        $Run.Code | Should -Be 0
    }
    It "D2 another drive under 5 GB free warns even above 10 percent; one with enough space is information" {
        $Run = Invoke-OZOSut -Machine @{ Disks = @(@{ DeviceID = "C:"; Size = [Int64]256GB; FreeSpace = [Int64]100GB }, @{ DeviceID = "D:"; Size = [Int64]30GB; FreeSpace = [Int64]4GB }) }
        $Run.Out | Should -Match "LOG Warning: Drive D: has low free space: 4 GB free of 30 GB"
        $Run.Out | Should -Match "LOG Information: Drive C: has 100 GB free of 256 GB"
        $Run.Code | Should -Be 0
    }
    It "D3 drives that report no size are skipped with a warning, and every later task still runs (MF6)" {
        $Run = Invoke-OZOSut -Machine @{ Disks = @(@{ DeviceID = "E:"; Size = 0; FreeSpace = 0 }, @{ DeviceID = "F:"; Size = $null; FreeSpace = $null }, @{ DeviceID = "C:"; Size = [Int64]256GB; FreeSpace = [Int64]100GB }) }
        $Run.Out | Should -Match "LOG Warning: Drive E: reports no size"
        $Run.Out | Should -Match "LOG Warning: Drive F: reports no size"
        $Run.Out | Should -Match "LOG Information: Drive C: has 100 GB free"
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Repair-WindowsImage"
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Get-WindowsUpdate"
        $Run.Code | Should -Be 0
    }
    It "D4 a disk query that fails warns, and every later task still runs (SF11)" {
        $Run = Invoke-OZOSut -Machine @{ DiskThrows = $true }
        $Run.Out | Should -Match "LOG Warning: Unable to read disk free space: Fake disk CIM failure\."
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Repair-WindowsImage"
        $Run.Code | Should -Be 0
    }
}

Describe "Network adapters (MF5, SF7, D5)" {
    It "N1 cycles only physical adapters, never a Hyper-V vEthernet adapter" {
        $Run = Invoke-OZOSut -Machine @{ Adapters = @(@{ Name = "Ethernet"; ifIndex = 20; Status = "Up"; Physical = $true }, @{ Name = "vEthernet (Default Switch)"; ifIndex = 5; Status = "Up"; Physical = $false }) }
        $Calls = Get-OZOCallLine -Run $Run
        $Calls | Should -Contain "Disable-NetAdapter Ethernet"
        $Run.Out | Should -Match "LOG Information: Managing all active physical network adapters \(you may briefly lose connectivity\)\."
        @($Calls | Where-Object { $_ -like "*vEthernet*" }).Count | Should -Be 0
        $Run.Code | Should -Be 0
    }
    It "N2 skips the reset with a warning in a Remote Desktop session; the other tasks run" {
        $Run = Invoke-OZOSut -SessionName "RDP-Tcp#3"
        $Run.Out | Should -Match "LOG Warning: Skipping the network adapter reset in a Remote Desktop session"
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -match "NetAdapter|RenewDHCPLease" }).Count | Should -Be 0
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Process gpupdate\.exe"
        $Run.Code | Should -Be 0
    }
    It "N3 -SkipNetworkAdapterReset leaves the adapters alone; the other tasks run" {
        $Run = Invoke-OZOSut -Argument @("-SkipNetworkAdapterReset")
        $Run.Out | Should -Match "LOG Information: Skipping the network adapter reset \(SkipNetworkAdapterReset\)\."
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -match "NetAdapter|RenewDHCPLease" }).Count | Should -Be 0
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Process gpupdate\.exe"
        $Run.Code | Should -Be 0
    }
    It "N4 renews the DHCP lease of the configuration whose InterfaceIndex is the adapter's ifIndex, and no other (MF5)" {
        $Run = Invoke-OZOSut -Machine @{ Configs = @(@{ Index = 20; InterfaceIndex = 7; DHCPEnabled = $true }, @{ Index = 3; InterfaceIndex = 20; DHCPEnabled = $true }) }
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "RenewDHCPLease*" }) | Should -Be @("RenewDHCPLease InterfaceIndex=20")
        $Run.Code | Should -Be 0
    }
    It "N5 a re-enable that fails twice is retried once, then logged as an error saying how to recover, and the run exits 1 (SF7)" {
        $Run = Invoke-OZOSut -Machine @{ EnableFails = @("Ethernet", "Ethernet") }
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -eq "Enable-NetAdapter Ethernet" }).Count | Should -Be 2
        $Run.Out | Should -Match "LOG Error: Failed to re-enable Ethernet: .*still disabled.*Enable-NetAdapter -Name 'Ethernet'"
        $Run.Code | Should -Be 1
    }
    It "N6 a re-enable that fails once and then works re-enables the adapter, and the run exits 0" {
        $Run = Invoke-OZOSut -Machine @{ EnableFails = @("Ethernet") }
        $Run.Out | Should -Match "LOG Information: Re-enabled Ethernet\."
        $Run.Code | Should -Be 0
    }
    It "N7 waits for the adapter to report Up before the next task (SF7)" {
        $Run = Invoke-OZOSut -Machine @{ WaitStatus = @("Disconnected", "Disconnected", "Up") }
        $Calls = Get-OZOCallLine -Run $Run
        @($Calls | Where-Object { $_ -like "Start-Sleep*" }).Count | Should -Be 2
        (Get-OZOIndex -Lines $Calls -Pattern "^Start-Sleep") | Should -BeLessThan (Get-OZOIndex -Lines $Calls -Pattern "^Process gpupdate")
        $Run.Code | Should -Be 0
    }
    It "N8 an adapter that doesn't come back within the limit is a warning, not a hang (SF7)" {
        $Run = Invoke-OZOSut -Machine @{ WaitStatus = @(1..40 | ForEach-Object { "Disconnected" }) }
        $Run.Out | Should -Match "LOG Warning: Ethernet didn't report a connection within 60 seconds"
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "Start-Sleep*" }).Count | Should -Be 30
        $Run.Code | Should -Be 0
    }
    It "N9 an adapter that can't be disabled is a failure with the error, and the run exits 1" {
        $Run = Invoke-OZOSut -Machine @{ DisableFails = @("Ethernet") }
        $Run.Out | Should -Match "LOG Warning: Failed to disable Ethernet\. Error message is: Fake: unable to disable Ethernet"
        $Run.Code | Should -Be 1
    }
}

Describe "Windows updates (MF4, SF4, D5)" {
    It "U1 an unreachable catalog is a failure, and no update search runs (MF4)" {
        $Run = Invoke-OZOSut -Machine @{ CatalogReachable = $false }
        $Run.Out | Should -Match "LOG Warning: Unable to reach the Windows Update catalog\."
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "Get-WindowsUpdate*" }).Count | Should -Be 0
        $Run.Code | Should -Be 1
    }
    It "U2 a missing or unsigned PSWindowsUpdate fails the update task with the reason; the other tasks still run, and the run exits 1 (D5, M1)" {
        $Run = Invoke-OZOSut -Machine @{ PswuImported = $false; PswuReason = "PSWindowsUpdate 2.2.1.5 isn't installed. Fake reason." }
        $Run.Out | Should -Match "LOG Warning: Unable to check for Windows updates: PSWindowsUpdate 2\.2\.1\.5 isn't installed\. Fake reason\."
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "*-WindowsUpdate*" }).Count | Should -Be 0
        $Run.Out | Should -Match "No pending reboot detected" -Because "the pending-reboot check, after the updates, still runs"
        $Run.Code | Should -Be 1
    }
    It "U3 installs with -AcceptAll -IgnoreReboot, unchanged (D5), and logs the updates it found" {
        $Run = Invoke-OZOSut -Machine @{ Updates = @(@{ KB = "KB5000001"; Title = "Cumulative update" }); UpdateResults = @(@{ KB = "KB5000001"; Title = "Cumulative update"; Result = "Installed"; RebootRequired = $false }) }
        (Get-OZOCallLine -Run $Run) | Should -Contain "Install-WindowsUpdate AcceptAll=True IgnoreReboot=True"
        $Run.Out | Should -Match "LOG Information: Found 1 pending Windows updates: KB5000001 Cumulative update\."
        $Run.Out | Should -Match "LOG Information: Installed Windows updates\."
        $Run.Code | Should -Be 0
    }
    It "U4 an update whose result is Failed is a warning naming it, not 'Installed', and the run exits 1 (SF4)" {
        $Run = Invoke-OZOSut -Machine @{ Updates = @(@{ KB = "KB1"; Title = "x" }); UpdateResults = @(@{ KB = "KB1"; Title = "x"; Result = "Failed"; RebootRequired = $false }) }
        $Run.Out | Should -Match "LOG Warning: Unable to install Windows update KB1 x: the result is Failed\."
        $Run.Out | Should -Not -Match "Installed Windows updates"
        $Run.Code | Should -Be 1
    }
    It "U5 an update that needs a restart makes the run exit 3010" {
        $Run = Invoke-OZOSut -Machine @{ Updates = @(@{ KB = "KB2"; Title = "y" }); UpdateResults = @(@{ KB = "KB2"; Title = "y"; Result = "Installed"; RebootRequired = $true }) }
        $Run.Code | Should -Be 3010
    }
    It "U6 a search that fails logs its error, and the run exits 1 (SF10)" {
        $Run = Invoke-OZOSut -Machine @{ GetUpdateThrows = "boom-search" }
        $Run.Out | Should -Match "LOG Warning: Unable to query for Windows updates: boom-search"
        $Run.Code | Should -Be 1
    }
}

Describe "-WhatIf (MF3, L3)" {
    It "W1 -WhatIf -Reboot changes nothing: no DISM, SFC, DNS flush, adapter change, DHCP renewal, gpupdate, update install or restart" {
        $Run = Invoke-OZOSut -Argument @("-WhatIf", "-Reboot") -Machine @{ Configs = @(@{ Index = 99; InterfaceIndex = 20; DHCPEnabled = $true }); Updates = @(@{ KB = "KB3"; Title = "z" }); UpdateResults = @(@{ KB = "KB3"; Title = "z"; Result = "Installed"; RebootRequired = $false }) }
        $Changing = @(Get-OZOCallLine -Run $Run | Where-Object { $_ -match "^(Repair-WindowsImage|Process |Clear-DnsClientCache|Disable-NetAdapter|Enable-NetAdapter|RenewDHCPLease|Install-WindowsUpdate|Restart-Computer)" })
        $Changing | Should -BeNullOrEmpty
        $Run.Out | Should -Not -Match "Unexpected error|Exception"
        (Get-OZOCallLine -Run $Run) -join "`n" | Should -Match "Get-WindowsUpdate" -Because "the update search only reads, so it still runs"
        $Run.Code | Should -Be 0
    }
    It "W2 -WhatIf without -Reboot still reports a pending restart with 3010 (D5)" {
        $Run = Invoke-OZOSut -Argument @("-WhatIf") -Machine @{ WuReboot = "yes" }
        $Run.Code | Should -Be 3010
    }
}

Describe "Refusals (MF1)" {
    It "M1 a non-interactive session with -Reboot runs no task, never restarts, and exits 1" {
        $Run = Invoke-OZOSut -Argument @("-Reboot") -Machine @{ Interactive = $false }
        $Run.Out | Should -Match "LOG Error: Please run this script in an interactive session\."
        Get-OZOCallLine -Run $Run | Should -BeNullOrEmpty
        $Run.Code | Should -Be 1
    }
}

Describe "32-bit PowerShell on 64-bit Windows, relaunch logic (MF2)" {
    It "R1 relaunches in 64-bit Windows PowerShell through Sysnative, marked, does nothing itself, and passes on exit code <Code>" -ForEach @(@{ Code = 0 }, @{ Code = 1 }, @{ Code = 3010 }) {
        $Run = Invoke-OZOSut -Machine @{ Wow64 = "1"; RelaunchExit = $Code }
        $Relaunch = @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "Relaunch *" })
        $Relaunch.Count | Should -Be 1
        $Relaunch[0] | Should -BeLike ("Relaunch *\Sysnative\WindowsPowerShell\v1.0\powershell.exe *-File """ + $script:Copy + """* MARKER=1")
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -notlike "Relaunch *" }) | Should -BeNullOrEmpty
        $Run.Out | Should -Match "relaunching in 64-bit Windows PowerShell"
        # The relaunch line is logged before the child starts and the exit code line after it (MessageAction); W64a checks the same with a real child, but skips without 32-bit PowerShell
        $Started = Get-OZOIndex -Lines $Run.Lines -Pattern "^LOG Information: Running in 32-bit PowerShell on 64-bit Windows; relaunching in 64-bit Windows PowerShell\.$"
        $Child = Get-OZOIndex -Lines $Run.Lines -Pattern "^CALL Relaunch "
        $Finished = Get-OZOIndex -Lines $Run.Lines -Pattern ("^LOG Information: 64-bit Windows PowerShell finished with exit code " + $Code + "\.$")
        $Started | Should -BeGreaterOrEqual 0
        $Started | Should -BeLessThan $Child
        $Finished | Should -BeGreaterThan $Child
        $Run.Code | Should -Be $Code
    }
    It "R2 passes on -Reboot, -SkipNetworkAdapterReset and -WhatIf, and -NonInteractive because this host had it" {
        $Run = Invoke-OZOSut -Argument @("-Reboot", "-SkipNetworkAdapterReset", "-WhatIf") -Machine @{ Wow64 = "1" }
        $Relaunch = @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "Relaunch *" })
        $Relaunch.Count | Should -Be 1
        $Relaunch[0] | Should -Match " -Reboot( |$)"
        $Relaunch[0] | Should -Match " -SkipNetworkAdapterReset( |$)"
        $Relaunch[0] | Should -Match " -WhatIf( |$)"
        $Relaunch[0] | Should -Match " -NonInteractive "
        @(Get-OZOCallLine -Run $Run | Where-Object { $_ -eq "Restart-Computer" }).Count | Should -Be 0 -Because "only the 64-bit child restarts"
    }
    It "R3 doesn't pass on switches that weren't given" {
        $Run = Invoke-OZOSut -Machine @{ Wow64 = "1" }
        $Relaunch = @(Get-OZOCallLine -Run $Run | Where-Object { $_ -like "Relaunch *" })
        $Relaunch.Count | Should -Be 1
        $Relaunch[0] | Should -Not -Match "-Reboot|-WhatIf|-Confirm|-SkipNetworkAdapterReset"
    }
    It "R4 refuses to relaunch again from a relaunched process, never restarts, and exits 1" {
        $Run = Invoke-OZOSut -Argument @("-Reboot") -Machine @{ Wow64 = "1" } -Environment @{ OZO_WSD_RELAUNCHED = "1" }
        $Run.Out | Should -Match "LOG Error: Still running in 32-bit PowerShell after relaunching"
        Get-OZOCallLine -Run $Run | Should -BeNullOrEmpty
        $Run.Code | Should -Be 1
    }
    It "R5 exits 1 with a clear message when 64-bit Windows PowerShell can't be started, and never restarts" {
        $Run = Invoke-OZOSut -Argument @("-Reboot") -Machine @{ Wow64 = "1"; ProcessThrows = "powershell.exe" }
        $Run.Out | Should -Match "LOG Error: Unable to start .*Sysnative.*run this script from 64-bit Windows PowerShell"
        Get-OZOCallLine -Run $Run | Should -BeNullOrEmpty
        $Run.Code | Should -Be 1
    }
}

Describe "From 32-bit Windows PowerShell on 64-bit Windows, real runs (MF2)" {
    BeforeAll {
        $script:Has32 = [Environment]::Is64BitOperatingSystem -and (Test-Path -LiteralPath $script:PowerShell32 -PathType Leaf)
    }
    It "W64a relaunches in 64-bit Windows PowerShell, which runs the tasks, and exits 0" {
        If (-not $script:Has32) { Set-ItResult -Skipped -Because "this machine has no 32-bit Windows PowerShell" }
        $Run = Invoke-OZOSut -PowerShell $script:PowerShell32 -Machine @{ Wow64 = "real"; RealRelaunch = $true }
        $Run.Out | Should -Match "relaunching in 64-bit Windows PowerShell"
        (Get-OZOIndex -Lines $Run.Lines -Pattern "relaunching in 64-bit Windows PowerShell") | Should -BeLessThan (Get-OZOIndex -Lines $Run.Lines -Pattern "^CALL ") -Because "the relaunch is logged as it happens, before the child's own work (MessageAction)"
        (Get-OZOCallLine -Run $Run) | Should -Contain "Process sfc.exe /scannow"
        $Run.Out | Should -Match "finished with exit code 0"
        $Run.Code | Should -Be 0
    }
    It "W64b passes on the 64-bit child's exit code 1" {
        If (-not $script:Has32) { Set-ItResult -Skipped -Because "this machine has no 32-bit Windows PowerShell" }
        $Run = Invoke-OZOSut -PowerShell $script:PowerShell32 -Machine @{ Wow64 = "real"; RealRelaunch = $true; SfcExit = 1 }
        $Run.Out | Should -Match "SFC.*exit code 1"
        $Run.Code | Should -Be 1
    }
    It "W64c passes on -Reboot: the 64-bit child runs the tasks and restarts, the 32-bit parent doesn't (MF1)" {
        If (-not $script:Has32) { Set-ItResult -Skipped -Because "this machine has no 32-bit Windows PowerShell" }
        $Run = Invoke-OZOSut -PowerShell $script:PowerShell32 -Argument @("-Reboot") -Machine @{ Wow64 = "real"; RealRelaunch = $true }
        $Calls = Get-OZOCallLine -Run $Run
        $Calls | Should -Contain "Process sfc.exe /scannow"
        @($Calls | Where-Object { $_ -eq "Restart-Computer" }).Count | Should -Be 1
        (Get-OZOIndex -Lines $Run.Lines -Pattern "^CALL Restart-Computer") | Should -BeLessThan (Get-OZOIndex -Lines $Run.Lines -Pattern "finished with exit code")
        $Run.Code | Should -Be 0
    }
}
