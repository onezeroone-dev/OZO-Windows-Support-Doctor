# Function tests: the script's functions, loaded from the real file by AST, tested one at a time under strict mode.
# Every command that changes the machine has a fail-closed mock in the outer BeforeAll; a test that needs one to work mocks it again.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSAvoidGlobalVars', '', Justification = 'The log recorder lives in one global so that mock bodies can reach it; inside a mock, $script: can mean the script under test (powershell-pitfalls.md).')]
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helpers that build fake objects in memory; they have no -WhatIf to honour.')]
Param ()

BeforeAll {
    Set-StrictMode -Version Latest
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestSupport.ps1")
    # The stand-in modules, so that their commands exist to be mocked; they fail closed (powershell-pitfalls.md)
    Import-Module -Name (Join-Path -Path $script:OZOModuleFixture -ChildPath "OZOLogger\OZOLogger.psd1") -Force -ErrorAction Stop
    Import-Module -Name (Join-Path -Path $script:OZOModuleFixture -ChildPath "PSWindowsUpdate\2.2.1.5\PSWindowsUpdate.psd1") -Force -ErrorAction Stop
    # The development OZO and OZOFiles modules, whose functions the script calls (1.1.1); OZO first, so that OZOFiles' RequiredModules finds it loaded rather than an installed copy
    ForEach ($Manifest in $script:OZODevModuleManifest) { Import-Module -Name $Manifest -Force -ErrorAction Stop }
    . (Get-OZOFunctionScriptBlock -Path $script:OZOScriptPath)

    Function New-OZOFakeAdapter {
        Param ([String] $Name = "Ethernet", [Int32] $Index = 20, [String] $Status = "Up")
        return [PSCustomObject]@{ Name = $Name; ifIndex = $Index; Status = $Status }
    }
    Function Get-OZOLogText {
        return ($global:OZOLog -join "`n")
    }
}

AfterAll {
    Remove-Variable -Name OZOLog -Scope Global -ErrorAction SilentlyContinue
    Remove-Module -Name OZOFiles, OZO, OZOLogger, PSWindowsUpdate -Force -ErrorAction SilentlyContinue
}

Describe "ozo-windows-support-doctor functions" {
    BeforeAll {
        # Fail-closed defaults: nothing below may reach the machine without a test's own mock
        Mock Invoke-OZOProcess { throw "Test guard: Invoke-OZOProcess called without a test's own mock." }
        Mock Invoke-OZOProcess { throw "Test guard: Invoke-OZOProcess called from the OZO module without a test's own mock." } -ModuleName OZO
        Mock Repair-WindowsImage { throw "Test guard: Repair-WindowsImage." }
        Mock Clear-DnsClientCache { throw "Test guard: Clear-DnsClientCache." }
        Mock Disable-NetAdapter { throw "Test guard: Disable-NetAdapter." }
        Mock Enable-NetAdapter { throw "Test guard: Enable-NetAdapter." }
        Mock Invoke-CimMethod { throw "Test guard: Invoke-CimMethod." } -RemoveParameterType InputObject
        Mock Restart-Computer { throw "Test guard: Restart-Computer." }
        Mock Get-WindowsUpdate { throw "Test guard: Get-WindowsUpdate." }
        Mock Install-WindowsUpdate { throw "Test guard: Install-WindowsUpdate." }
        Mock Start-Sleep { throw "Test guard: Start-Sleep." }
        Mock Get-OZOUpdateAgentRebootRequired { throw "Test guard: Get-OZOUpdateAgentRebootRequired." } -ModuleName OZO
        # The links or junctions in TestDrive's own path, such as a redirected %TEMP%; the tests that build junctions under TestDrive skip when there are any, as they can't tell those from their own
        $script:TestDriveLink = @()
        # Determine if the function exists (it doesn't in older versions of the script, whose LK tests then fail on their own)
        If ($null -ne (Get-Command -Name Get-OZOReparsePoint -CommandType Function -ErrorAction SilentlyContinue)) {
            # Function exists; find the links or junctions
            $script:TestDriveLink = @(Get-OZOReparsePoint -LiteralPath (Get-OZOTestDriveRoot) -Ancestors)
        }
        $script:TestDriveLinkReason = "TestDrive (" + (Get-OZOTestDriveRoot) + ") is reached through a link or junction (" + ($script:TestDriveLink -join "; ") + "), which this test can't tell from the junctions it creates"
    }
    BeforeEach {
        $global:OZOLog = [System.Collections.Generic.List[String]]::new()
        Mock Write-OZOLog { $global:OZOLog.Add($Level + ": " + $Message) }
    }

    Context "Write-OZOLog" {
        It "WL1 writes through an OZOLogger object at the given level" {
            # The real function's script block, called directly, because Write-OZOLog itself is mocked for every other test
            $global:OZOLogged = $null
            Mock New-OZOLogger { $Logger = [PSCustomObject]@{}; $Logger | Add-Member -MemberType ScriptMethod -Name Write -Value { Param ($M, $L) $global:OZOLogged = $L + "|" + $M }; return $Logger }
            Try {
                & (Get-Item -LiteralPath Function:\Write-OZOLog).ScriptBlock -Message "hello" -Level "Warning"
                $global:OZOLogged | Should -Be "Warning|hello"
            } Finally {
                Remove-Variable -Name OZOLogged -Scope Global -ErrorAction SilentlyContinue
            }
        }
        It "WL2 warns instead of failing when OZOLogger can't write" {
            Mock New-OZOLogger { throw "no logger" }
            $Warnings = & { & (Get-Item -LiteralPath Function:\Write-OZOLog).ScriptBlock -Message "hello" -Level "Error" } 3>&1
            @($Warnings | ForEach-Object { [String]$_ }) | Should -Be @("Unable to write to the event log: hello")
        }
    }

    Context "Small helpers" {
        It "H1 New-OZOTaskResult returns the task, status, restart flag and signals" {
            $Result = New-OZOTaskResult -Task "DISM" -Status "Failed" -RestartNeeded $true -Signals @("DISM")
            $Result.Task | Should -Be "DISM"
            $Result.Status | Should -Be "Failed"
            $Result.RestartNeeded | Should -BeTrue
            @($Result.Signals) | Should -Be @("DISM")
        }
        It "H2 Get-OZOPropertyValue (OZO) returns nothing for a missing object or property under strict mode" {
            Get-OZOPropertyValue -InputObject $null -Name "X" | Should -BeNullOrEmpty
            Get-OZOPropertyValue -InputObject ([PSCustomObject]@{ A = 1 }) -Name "X" | Should -BeNullOrEmpty
            Get-OZOPropertyValue -InputObject ([PSCustomObject]@{ A = 1 }) -Name "A" | Should -Be 1
        }
        It "H3 Get-OZOSystemPath and Get-OZOSystemDrive ignore a SystemRoot and SystemDrive that unelevated code changed (SF8, L2)" {
            $SavedRoot = $env:SystemRoot
            $SavedDrive = $env:SystemDrive
            Try {
                $env:SystemRoot = (Get-OZOTestDriveRoot) + "Windows"
                $env:SystemDrive = "Q:"
                Get-OZOSystemPath | Should -Be ([Environment]::SystemDirectory)
                Get-OZOSystemDrive | Should -Be ([System.IO.Path]::GetPathRoot([Environment]::SystemDirectory).TrimEnd("\"))
            } Finally {
                $env:SystemRoot = $SavedRoot
                $env:SystemDrive = $SavedDrive
            }
        }
        It "H4 Test-OZORemoteDesktopSession is true only for an RDP- session name" -ForEach @(@{ SessionValue = "RDP-Tcp#0"; Expected = $true }, @{ SessionValue = "Console"; Expected = $false }, @{ SessionValue = $null; Expected = $false }) {
            $Saved = $env:SESSIONNAME
            Try {
                $env:SESSIONNAME = $SessionValue
                Test-OZORemoteDesktopSession | Should -Be $Expected
            } Finally {
                $env:SESSIONNAME = $Saved
            }
        }
        It "H6 Test-OZOProcessScript (OZO) is false without a script path, or for a script this process wasn't started to run" {
            Test-OZOProcessScript -ScriptPath "" | Should -BeFalse
            Test-OZOProcessScript -ScriptPath ("C:\x\not-started-" + [Guid]::NewGuid().ToString("N") + ".ps1") | Should -BeFalse
        }
        It "H7 Test-OZOProcessScript (OZO) is <Expected> for the command line <Case>" -ForEach @(
            @{ Case = "-File with this script"; Line = @("powershell.exe", "-NoProfile", "-File", "C:\x\ozo-windows-support-doctor.ps1"); Expected = $true },
            @{ Case = "-File with this script under another folder and a switch after it"; Line = @("powershell.exe", "-File", "D:\Tools\ozo-windows-support-doctor.ps1", "-Reboot"); Expected = $true },
            @{ Case = "-NoExit before -File"; Line = @("powershell.exe", "-NoExit", "-File", "C:\x\ozo-windows-support-doctor.ps1"); Expected = $false },
            @{ Case = "-noe before -File"; Line = @("powershell.exe", "-noe", "-File", "C:\x\ozo-windows-support-doctor.ps1"); Expected = $false },
            @{ Case = "another script first"; Line = @("powershell.exe", "-File", "C:\x\wrapper.ps1", "C:\x\ozo-windows-support-doctor.ps1"); Expected = $false },
            @{ Case = "a script whose name only ends the same"; Line = @("powershell.exe", "-File", "C:\x\my-ozo-windows-support-doctor.ps1"); Expected = $false },
            @{ Case = "no script at all"; Line = @("powershell.exe", "-NoProfile"); Expected = $false }
        ) {
            Test-OZOProcessScript -ScriptPath "C:\x\ozo-windows-support-doctor.ps1" -CommandLineArgument $Line | Should -Be $Expected
        }
    }

    Context "OZO's relaunch functions, through a copy of the main block's call (MF2)" {
        BeforeAll {
            # A copy of the main block's call, with the script's marker, switches and logger; the main block itself is covered by Script.Tests R1-R5 and W64a-c
            Function Invoke-OZOTestRelaunch {
                Param ([String] $ScriptPath, [Hashtable] $BoundParameters = @{})
                return (Invoke-OZO64BitRelaunch -ScriptPath $ScriptPath -BoundParameters $BoundParameters -MarkerName "OZO_WSD_RELAUNCHED" -SwitchName "Reboot", "SkipNetworkAdapterReset" -MessageAction { Param ($Level, $Text) Write-OZOLog -Message $Text -Level $Level }).ExitCode
            }
        }
        It "RA1 passes on only the switches that are set, quotes the path, and adds -NonInteractive only when the host had it (1.1.0's command lines)" {
            $Line = Get-OZORelaunchArgument -ScriptPath "C:\Some Folder\s.ps1" -BoundParameters @{ Reboot = [Switch]$true; SkipNetworkAdapterReset = [Switch]$false; WhatIf = [Switch]$true } -HostArgument @("powershell.exe", "-File", "x.ps1") -SwitchName "Reboot", "SkipNetworkAdapterReset"
            $Line | Should -Be '-NoProfile -ExecutionPolicy Bypass -File "C:\Some Folder\s.ps1" -Reboot -WhatIf'
            $Line = Get-OZORelaunchArgument -ScriptPath "C:\s.ps1" -BoundParameters @{ SkipNetworkAdapterReset = [Switch]$true; Confirm = [Switch]$true } -HostArgument @("powershell.exe", "-noni", "-File", "x.ps1") -SwitchName "Reboot", "SkipNetworkAdapterReset"
            $Line | Should -Be '-NoProfile -ExecutionPolicy Bypass -NonInteractive -File "C:\s.ps1" -SkipNetworkAdapterReset -Confirm'
            $Line = Get-OZORelaunchArgument -ScriptPath "C:\s.ps1" -BoundParameters @{ Verbose = [Switch]$true; Debug = [Switch]$true } -HostArgument @("powershell.exe", "-File", "x.ps1") -SwitchName "Reboot", "SkipNetworkAdapterReset"
            $Line | Should -Be '-NoProfile -ExecutionPolicy Bypass -File "C:\s.ps1" -Verbose -Debug'
        }
        It "RA2 marks the child, removes the mark afterwards, returns the child's exit code, and logs 1.1.0's two lines in order" {
            $Script = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath "s.ps1"
            Set-Content -LiteralPath $Script -Value "#"
            $global:OZOMarker = $null
            Mock Invoke-OZOProcess { $global:OZOMarker = [Environment]::GetEnvironmentVariable("OZO_WSD_RELAUNCHED", "Process"); return 3010 } -ModuleName OZO
            Try {
                Invoke-OZOTestRelaunch -ScriptPath $Script | Should -Be 3010
                $global:OZOMarker | Should -Be "1"
                [Environment]::GetEnvironmentVariable("OZO_WSD_RELAUNCHED", "Process") | Should -BeNullOrEmpty
                @($global:OZOLog) | Should -Be @("Information: Running in 32-bit PowerShell on 64-bit Windows; relaunching in 64-bit Windows PowerShell.", "Information: 64-bit Windows PowerShell finished with exit code 3010.")
            } Finally {
                Remove-Variable -Name OZOMarker -Scope Global -ErrorAction SilentlyContinue
            }
        }
        It "RA3 refuses to relaunch from a relaunched process" {
            [Environment]::SetEnvironmentVariable("OZO_WSD_RELAUNCHED", "1", "Process")
            Try {
                Invoke-OZOTestRelaunch -ScriptPath $PSCommandPath | Should -Be 1
            } Finally {
                [Environment]::SetEnvironmentVariable("OZO_WSD_RELAUNCHED", $null, "Process")
            }
            Should -Invoke Invoke-OZOProcess -ModuleName OZO -Times 0 -Exactly
            Get-OZOLogText | Should -Be "Error: Still running in 32-bit PowerShell after relaunching; run this script from 64-bit Windows PowerShell."
        }
        It "RA4 returns 1 when there is no script file (MF2)" {
            Invoke-OZOTestRelaunch -ScriptPath "" | Should -Be 1
            Invoke-OZOTestRelaunch -ScriptPath ((Get-OZOTestDriveRoot) + "missing.ps1") | Should -Be 1
            Should -Invoke Invoke-OZOProcess -ModuleName OZO -Times 0 -Exactly
            @($global:OZOLog | Where-Object { $_ -eq "Error: Running in 32-bit PowerShell on 64-bit Windows, and the script file can't be found to relaunch it; run it from 64-bit Windows PowerShell." }).Count | Should -Be 2
        }
        It "RA5 returns 1 and removes the mark when 64-bit PowerShell can't be started" {
            $Script = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath "s5.ps1"
            Set-Content -LiteralPath $Script -Value "#"
            Mock Invoke-OZOProcess { throw [System.ComponentModel.Win32Exception]::new(2) } -ModuleName OZO
            Invoke-OZOTestRelaunch -ScriptPath $Script | Should -Be 1
            [Environment]::GetEnvironmentVariable("OZO_WSD_RELAUNCHED", "Process") | Should -BeNullOrEmpty
            Get-OZOLogText | Should -Match "Error: Unable to start .*\\Sysnative\\WindowsPowerShell\\v1\.0\\powershell\.exe; run this script from 64-bit Windows PowerShell\. "
        }
    }

    Context "Test-OZODiskFreeSpace thresholds (D5)" {
        BeforeEach {
            Mock Get-OZOSystemDrive { "C:" }
        }
        It "DF1 <Drive> with <Free> bytes free of <Size> is <Level>" -ForEach @(
            @{ Drive = "C:"; Size = [Int64]100GB; Free = [Int64]20GB; Level = "Information" },
            @{ Drive = "C:"; Size = [Int64]100GB; Free = ([Int64]20GB - 1); Level = "Warning" },
            @{ Drive = "C:"; Size = [Int64]1000GB; Free = [Int64]100GB; Level = "Information" },
            @{ Drive = "C:"; Size = [Int64]1000GB; Free = ([Int64]100GB - 1GB); Level = "Warning" },
            @{ Drive = "D:"; Size = [Int64]40GB; Free = [Int64]5GB; Level = "Information" },
            @{ Drive = "D:"; Size = [Int64]40GB; Free = ([Int64]5GB - 1); Level = "Warning" },
            @{ Drive = "D:"; Size = [Int64]1000GB; Free = ([Int64]99GB); Level = "Warning" }
        ) {
            Mock Get-CimInstance { [PSCustomObject]@{ DeviceID = $Drive; Size = $Size; FreeSpace = $Free } }
            $Result = Test-OZODiskFreeSpace
            @($global:OZOLog) | Should -HaveCount 1
            $global:OZOLog[0] | Should -BeLike ($Level + ": Drive " + $Drive + " *")
            $Result.Status | Should -Be @{ Information = "Succeeded"; Warning = "Warning" }[$Level]
        }
        It "DF2 asks for local fixed disks only, with -ErrorAction Stop so a CIM error reaches the Catch" {
            Mock Get-CimInstance { } -ParameterFilter { $ClassName -eq "Win32_LogicalDisk" -and $Filter -eq "DriveType = 3" -and $ErrorAction -eq "Stop" }
            (Test-OZODiskFreeSpace).Status | Should -Be "Succeeded"
            Get-OZOLogText | Should -Match "Found no local fixed disks"
            Should -Invoke Get-CimInstance -Times 1 -Exactly
        }
        It "DF3 a CIM error is a warning with the error, and checks no disk" {
            Mock Get-CimInstance { throw "cim down" }
            (Test-OZODiskFreeSpace).Status | Should -Be "Warning"
            Get-OZOLogText | Should -Be "Warning: Unable to read disk free space: cim down"
        }
    }

    Context "Invoke-OZOProcess (OZO; real child processes)" {
        It "IP1 starts the program for real and returns its exit code <Code>" -ForEach @(@{ Code = 3 }, @{ Code = 0 }) {
            # The real function's script block, because the outer BeforeAll mocks Invoke-OZOProcess; cmd.exe from System32 only exits with the code
            $Cmd = Join-Path -Path ([Environment]::SystemDirectory) -ChildPath "cmd.exe"
            & (Get-Item -LiteralPath Function:\Invoke-OZOProcess).ScriptBlock -FilePath $Cmd -Arguments ("/c exit " + $Code) | Should -Be $Code
        }
        It "IP2 throws when the program doesn't exist" {
            { & (Get-Item -LiteralPath Function:\Invoke-OZOProcess).ScriptBlock -FilePath ((Get-OZOTestDriveRoot) + "missing.exe") -Arguments "/x" } | Should -Throw
        }
    }

    Context "Repairs (MF3, SF2, SF3, SF8)" {
        It "RP1 DISM runs with Online, RestoreHealth and NoRestart" {
            Mock Repair-WindowsImage { [PSCustomObject]@{ ImageHealthState = "Healthy"; RestartNeeded = $false } }
            (Repair-OZOWindowsImage).Status | Should -Be "Succeeded"
            Should -Invoke Repair-WindowsImage -Times 1 -Exactly -ParameterFilter { $Online -and $RestoreHealth -and $NoRestart }
        }
        It "RP2 -WhatIf skips DISM, SFC, the DNS flush and gpupdate" {
            Mock Get-CimInstance { [PSCustomObject]@{ PartOfDomain = $true } }
            (Repair-OZOWindowsImage -WhatIf).Status | Should -Be "Skipped"
            (Invoke-OZOSystemFileCheck -WhatIf).Status | Should -Be "Skipped"
            (Clear-OZODnsCache -WhatIf).Status | Should -Be "Skipped"
            (Update-OZOGroupPolicy -WhatIf).Status | Should -Be "Skipped"
            Should -Invoke Repair-WindowsImage -Times 0 -Exactly
            Should -Invoke Invoke-OZOProcess -Times 0 -Exactly
            Should -Invoke Clear-DnsClientCache -Times 0 -Exactly
        }
        It "RP3 starts sfc.exe from the System32 folder that Windows reports (SF8)" {
            $Fake = (Get-OZOTestDriveRoot) + "System32"
            Mock Get-OZOSystemPath { $Fake }
            Mock Invoke-OZOProcess { 0 }
            (Invoke-OZOSystemFileCheck).Status | Should -Be "Succeeded"
            Should -Invoke Invoke-OZOProcess -Times 1 -Exactly -ParameterFilter { $FilePath -eq (Join-Path -Path $Fake -ChildPath "sfc.exe") -and $Arguments -eq "/scannow" }
        }
        It "RP4 the DNS flush doesn't ask again after the task's own confirmation" {
            Mock Clear-DnsClientCache { }
            (Clear-OZODnsCache).Status | Should -Be "Succeeded"
            Should -Invoke Clear-DnsClientCache -Times 1 -Exactly -ParameterFilter { $PesterBoundParameters.ContainsKey("Confirm") -and $Confirm -eq $false }
        }
        It "RP5 Group Policy is skipped off a domain and fails when the domain can't be read" {
            Mock Get-CimInstance { [PSCustomObject]@{ PartOfDomain = $false } }
            (Update-OZOGroupPolicy).Status | Should -Be "Skipped"
            Mock Get-CimInstance { throw "cim down" }
            (Update-OZOGroupPolicy).Status | Should -Be "Failed"
            Get-OZOLogText | Should -Match "cim down"
            Should -Invoke Invoke-OZOProcess -Times 0 -Exactly
        }
    }

    Context "Reset-OZONetworkAdapter and Wait-OZONetworkAdapter (MF5, SF7, D5)" {
        BeforeEach {
            Mock Get-NetAdapter { New-OZOFakeAdapter } -ParameterFilter { $Physical }
            Mock Get-NetAdapter { New-OZOFakeAdapter }
            Mock Get-CimInstance { [PSCustomObject]@{ InterfaceIndex = 20; DHCPEnabled = $true } }
            Mock Invoke-CimMethod { [PSCustomObject]@{ ReturnValue = [UInt32]0 } } -RemoveParameterType InputObject
            Mock Disable-NetAdapter { }
            Mock Enable-NetAdapter { }
        }
        It "NA1 lists physical adapters only, and looks up the configuration by InterfaceIndex (MF5)" {
            (Reset-OZONetworkAdapter).Status | Should -Be "Succeeded"
            Should -Invoke Get-NetAdapter -Times 1 -Exactly -ParameterFilter { $Physical }
            Should -Invoke Get-CimInstance -Times 1 -Exactly -ParameterFilter { $ClassName -eq "Win32_NetworkAdapterConfiguration" -and $Filter -eq "InterfaceIndex = 20" }
            Should -Invoke Invoke-CimMethod -Times 1 -Exactly -ParameterFilter { $MethodName -eq "RenewDHCPLease" }
        }
        It "NA2 doesn't renew a lease on an adapter without DHCP" {
            Mock Get-CimInstance { [PSCustomObject]@{ InterfaceIndex = 20; DHCPEnabled = $false } }
            (Reset-OZONetworkAdapter).Status | Should -Be "Succeeded"
            Should -Invoke Invoke-CimMethod -Times 0 -Exactly
        }
        It "NA3 a renewal that returns an error is only a warning, since re-enabling starts DHCP again" {
            Mock Invoke-CimMethod { [PSCustomObject]@{ ReturnValue = [UInt32]84 } } -RemoveParameterType InputObject
            (Reset-OZONetworkAdapter).Status | Should -Be "Succeeded"
            Get-OZOLogText | Should -Match "Warning: Unable to renew the IP address of Ethernet \(return value 84\)"
        }
        It "NA4 doesn't ask again after the task's own confirmation" {
            $null = Reset-OZONetworkAdapter
            Should -Invoke Disable-NetAdapter -Times 1 -Exactly -ParameterFilter { $Name -eq "Ethernet" -and $PesterBoundParameters.ContainsKey("Confirm") -and $Confirm -eq $false }
            Should -Invoke Enable-NetAdapter -Times 1 -Exactly -ParameterFilter { $Name -eq "Ethernet" -and $PesterBoundParameters.ContainsKey("Confirm") -and $Confirm -eq $false }
            Should -Invoke Invoke-CimMethod -Times 1 -Exactly -ParameterFilter { $PesterBoundParameters.ContainsKey("Confirm") -and $Confirm -eq $false }
        }
        It "NA5 -WhatIf changes no adapter and renews no lease" {
            (Reset-OZONetworkAdapter -WhatIf).Status | Should -Be "Skipped"
            Should -Invoke Invoke-CimMethod -Times 0 -Exactly
            Should -Invoke Disable-NetAdapter -Times 0 -Exactly
            Should -Invoke Enable-NetAdapter -Times 0 -Exactly
        }
        It "NA6 no active physical adapter is information, not a failure" {
            Mock Get-NetAdapter { New-OZOFakeAdapter -Status "Disconnected" } -ParameterFilter { $Physical }
            (Reset-OZONetworkAdapter).Status | Should -Be "Succeeded"
            Get-OZOLogText | Should -Match "Found no active physical network adapters"
        }
        It "NA7 looks up the configuration by each adapter's own ifIndex, not a fixed number (MF5)" {
            Mock Get-NetAdapter { New-OZOFakeAdapter -Name "Wi-Fi" -Index 7 } -ParameterFilter { $Physical }
            Mock Get-NetAdapter { New-OZOFakeAdapter -Name "Wi-Fi" -Index 7 }
            (Reset-OZONetworkAdapter).Status | Should -Be "Succeeded"
            Should -Invoke Get-CimInstance -Times 1 -Exactly -ParameterFilter { $ClassName -eq "Win32_NetworkAdapterConfiguration" -and $Filter -eq "InterfaceIndex = 7" }
        }
        It "NA8 a later adapter's warning doesn't hide an earlier adapter's failure, and every adapter is attempted" {
            Mock Get-NetAdapter { New-OZOFakeAdapter -Name "A" -Index 11; New-OZOFakeAdapter -Name "B" -Index 12 } -ParameterFilter { $Physical }
            Mock Get-NetAdapter { New-OZOFakeAdapter -Name $Name -Status "Disconnected" }
            Mock Disable-NetAdapter { throw "cannot disable A" } -ParameterFilter { $Name -eq "A" }
            (Reset-OZONetworkAdapter -TimeoutSeconds 0).Status | Should -Be "Failed"
            Should -Invoke Disable-NetAdapter -Times 1 -Exactly -ParameterFilter { $Name -eq "A" }
            Should -Invoke Disable-NetAdapter -Times 1 -Exactly -ParameterFilter { $Name -eq "B" }
            Should -Invoke Enable-NetAdapter -Times 1 -Exactly -ParameterFilter { $Name -eq "B" }
            Get-OZOLogText | Should -Match "Warning: B didn't report a connection within 0 seconds"
        }
        It "WA3 Wait-OZONetworkAdapter checks again after a status read that throws" {
            $global:OZOReads = 0
            Mock Start-Sleep { }
            Mock Get-NetAdapter { $global:OZOReads++; If ($global:OZOReads -eq 1) { throw "adapter not ready" }; New-OZOFakeAdapter -Status "Up" }
            Try {
                Wait-OZONetworkAdapter -Name "Ethernet" -TimeoutSeconds 10 -IntervalSeconds 2 | Should -BeTrue
                $global:OZOReads | Should -Be 2
                Should -Invoke Start-Sleep -Times 1 -Exactly
            } Finally {
                Remove-Variable -Name OZOReads -Scope Global -ErrorAction SilentlyContinue
            }
        }
        It "WA1 Wait-OZONetworkAdapter checks once and gives up at once with a zero limit" {
            Mock Get-NetAdapter { New-OZOFakeAdapter -Status "Disconnected" }
            Wait-OZONetworkAdapter -Name "Ethernet" -TimeoutSeconds 0 | Should -BeFalse
            Should -Invoke Start-Sleep -Times 0 -Exactly
        }
        It "WA2 Wait-OZONetworkAdapter sleeps the interval between checks and stops at the limit" {
            $global:OZOSleeps = 0
            Mock Start-Sleep { $global:OZOSleeps++; If ($global:OZOSleeps -gt 50) { throw "runaway" } }
            Mock Get-NetAdapter { New-OZOFakeAdapter -Status "Disconnected" }
            Try {
                Wait-OZONetworkAdapter -Name "Ethernet" -TimeoutSeconds 10 -IntervalSeconds 5 | Should -BeFalse
                $global:OZOSleeps | Should -Be 2
                Should -Invoke Start-Sleep -Times 2 -Exactly -ParameterFilter { $Seconds -eq 5 }
            } Finally {
                Remove-Variable -Name OZOSleeps -Scope Global -ErrorAction SilentlyContinue
            }
        }
    }

    Context "Test-OZOUpdateCatalog (MF4)" {
        It "UC1 is <Expected> when TcpTestSucceeded is <Tcp>" -ForEach @(@{ Tcp = $true; Expected = $true }, @{ Tcp = $false; Expected = $false }) {
            Mock Test-NetConnection { [PSCustomObject]@{ TcpTestSucceeded = $Tcp } }
            Test-OZOUpdateCatalog | Should -Be $Expected
        }
        It "UC2 is false when the test throws" {
            Mock Test-NetConnection { throw "no network" }
            Test-OZOUpdateCatalog | Should -BeFalse
        }
    }

    Context "Test-OZOModuleSignature (OZO), as Import-OZOPSWindowsUpdate calls it (D5, M1)" {
        BeforeEach {
            $script:Folder = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("pswu-" + [Guid]::NewGuid().ToString("N"))
            $null = New-Item -ItemType Directory -Path $script:Folder
            ForEach ($Name in @("PSWindowsUpdate.dll", "PSWindowsUpdate.psd1", "PSWindowsUpdate.psm1", "PSWindowsUpdate.Format.ps1xml", "PSWindowsUpdate.dll-Help.xml", "PSWindowsUpdate.xml", "PSGetModuleInfo.xml", "PSWUSettings.xml.tmp")) {
                Set-Content -LiteralPath (Join-Path -Path $script:Folder -ChildPath $Name) -Value "x"
            }
            $global:OZOSignature = @{}
            # Test-OZOModuleSignature is OZO's (1.1.1), so the mock goes into the module
            Mock -ModuleName OZO Get-AuthenticodeSignature {
                $Leaf = Split-Path -Path $LiteralPath -Leaf
                $Entry = @{ Status = "Valid"; Thumbprint = "44F9A4D2BB68267E25C23A70F7DE78C112785BC3"; Timestamp = $true }
                If ($global:OZOSignature.ContainsKey($Leaf)) { $Entry = $global:OZOSignature[$Leaf] }
                $Signer = $null
                If ($null -ne $Entry.Thumbprint) { $Signer = [PSCustomObject]@{ Thumbprint = $Entry.Thumbprint } }
                $Stamp = $null
                If ($Entry.Timestamp) { $Stamp = [PSCustomObject]@{ Thumbprint = "TS" } }
                [PSCustomObject]@{ Status = $Entry.Status; SignerCertificate = $Signer; TimeStamperCertificate = $Stamp }
            }
            $script:Required = @("PSWindowsUpdate.dll", "PSWindowsUpdate.psd1", "PSWindowsUpdate.psm1", "PSWindowsUpdate.Format.ps1xml")
        }
        AfterEach {
            Remove-Variable -Name OZOSignature -Scope Global -ErrorAction SilentlyContinue
        }
        It "MS1 passes the four signed code files and leaves the help and settings files alone" {
            $Results = @(Test-OZOModuleSignature -Path $script:Folder -Thumbprint @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3") -RequiredFile $script:Required)
            $Results.Count | Should -Be 4
            @($Results | Where-Object { $_.Result -ne "Pass" }) | Should -BeNullOrEmpty
        }
        It "MS2 fails a code file signed by <Case>" -ForEach @(
            @{ Case = "another certificate"; Entry = @{ Status = "Valid"; Thumbprint = "0000000000000000000000000000000000000000"; Timestamp = $true }; Pattern = "signer 0000" },
            @{ Case = "no one"; Entry = @{ Status = "NotSigned"; Thumbprint = $null; Timestamp = $false }; Pattern = "Status NotSigned; signer none" },
            @{ Case = "the right certificate, without a timestamp"; Entry = @{ Status = "Valid"; Thumbprint = "44F9A4D2BB68267E25C23A70F7DE78C112785BC3"; Timestamp = $false }; Pattern = "timestamped False" },
            @{ Case = "the right certificate, with a broken signature"; Entry = @{ Status = "HashMismatch"; Thumbprint = "44F9A4D2BB68267E25C23A70F7DE78C112785BC3"; Timestamp = $true }; Pattern = "Status HashMismatch" }
        ) {
            $global:OZOSignature["PSWindowsUpdate.psm1"] = $Entry
            $Failures = @(Test-OZOModuleSignature -Path $script:Folder -Thumbprint @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3") -RequiredFile $script:Required | Where-Object { $_.Result -eq "Fail" })
            $Failures.Count | Should -Be 1
            $Failures[0].Path | Should -BeLike "*\PSWindowsUpdate.psm1"
            $Failures[0].Detail | Should -Match $Pattern
        }
        It "MS3 fails an extra unsigned script, and a missing required file" {
            Set-Content -LiteralPath (Join-Path -Path $script:Folder -ChildPath "planted.ps1") -Value "x"
            $global:OZOSignature["planted.ps1"] = @{ Status = "NotSigned"; Thumbprint = $null; Timestamp = $false }
            Remove-Item -LiteralPath (Join-Path -Path $script:Folder -ChildPath "PSWindowsUpdate.Format.ps1xml")
            $Failures = @(Test-OZOModuleSignature -Path $script:Folder -Thumbprint @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3") -RequiredFile $script:Required | Where-Object { $_.Result -eq "Fail" })
            @($Failures | ForEach-Object { (Split-Path -Path $_.Path -Leaf) + "=" + $_.Detail } | Sort-Object) | Should -Be @("planted.ps1=Status NotSigned; signer none; timestamped False", "PSWindowsUpdate.Format.ps1xml=Missing")
        }
        It "MS4 fails a junction inside the module folder" {
            If ($script:TestDriveLink.Count -gt 0) { Set-ItResult -Skipped -Because $script:TestDriveLinkReason }
            $Target = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("elsewhere-" + [Guid]::NewGuid().ToString("N"))
            $null = New-Item -ItemType Directory -Path $Target
            $null = New-Item -ItemType Junction -Path (Join-Path -Path $script:Folder -ChildPath "en-US") -Value $Target
            $Failures = @(Test-OZOModuleSignature -Path $script:Folder -Thumbprint @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3") -RequiredFile $script:Required | Where-Object { $_.Result -eq "Fail" })
            $Failures.Count | Should -Be 1
            $Failures[0].Detail | Should -Be "Link or junction"
        }
        It "MS5 fails an unsigned <Case>, and nothing else" -ForEach @(
            @{ Case = "program (.exe)"; RelativePath = "x.exe"; Hidden = $false },
            @{ Case = "catalog (.cat)"; RelativePath = "x.cat"; Hidden = $false },
            @{ Case = "CIM command file (.cdxml)"; RelativePath = "x.cdxml"; Hidden = $false },
            @{ Case = "script in a subfolder"; RelativePath = "en-US\planted.ps1"; Hidden = $false },
            @{ Case = "hidden script"; RelativePath = "hidden.ps1"; Hidden = $true },
            @{ Case = "script with an upper-case extension"; RelativePath = "PLANTED.PS1"; Hidden = $false }
        ) {
            $Planted = Join-Path -Path $script:Folder -ChildPath $RelativePath
            $null = New-Item -ItemType Directory -Path (Split-Path -Path $Planted -Parent) -Force
            Set-Content -LiteralPath $Planted -Value "x"
            If ($Hidden) { [System.IO.File]::SetAttributes($Planted, [System.IO.FileAttributes]::Hidden) }
            $global:OZOSignature[(Split-Path -Path $Planted -Leaf)] = @{ Status = "NotSigned"; Thumbprint = $null; Timestamp = $false }
            $Failures = @(Test-OZOModuleSignature -Path $script:Folder -Thumbprint @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3") -RequiredFile $script:Required | Where-Object { $_.Result -eq "Fail" })
            $Failures.Count | Should -Be 1
            $Failures[0].Path | Should -Be $Planted
            $Failures[0].Detail | Should -Be "Status NotSigned; signer none; timestamped False"
        }
    }

    Context "Get-OZOReparsePoint (OZOFiles), as Import-OZOPSWindowsUpdate calls it (R2-L1)" {
        BeforeEach {
            $script:Real = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("real-" + [Guid]::NewGuid().ToString("N"))
            $null = New-Item -ItemType Directory -Path (Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\2.2.1.5")
        }
        It "LK1 returns nothing for an ordinary folder and ordinary parents" {
            If ($script:TestDriveLink.Count -gt 0) { Set-ItResult -Skipped -Because $script:TestDriveLinkReason }
            @(Get-OZOReparsePoint -LiteralPath (Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\2.2.1.5") -Ancestors) | Should -BeNullOrEmpty
        }
        It "LK2 returns the folder itself when it is a junction" {
            If ($script:TestDriveLink.Count -gt 0) { Set-ItResult -Skipped -Because $script:TestDriveLinkReason }
            $Link = Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\9.9.9.9"
            $null = New-Item -ItemType Junction -Path $Link -Value (Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\2.2.1.5")
            @(Get-OZOReparsePoint -LiteralPath $Link -Ancestors) | Should -Be @($Link)
        }
        It "LK3 returns a parent that is a junction, for a folder reached through it" {
            If ($script:TestDriveLink.Count -gt 0) { Set-ItResult -Skipped -Because $script:TestDriveLinkReason }
            $Link = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("link-" + [Guid]::NewGuid().ToString("N"))
            $null = New-Item -ItemType Junction -Path $Link -Value $script:Real
            @(Get-OZOReparsePoint -LiteralPath (Join-Path -Path $Link -ChildPath "PSWindowsUpdate\2.2.1.5") -Ancestors) | Should -Be @($Link)
        }
        It "LK4 throws an I/O error for a folder that doesn't exist, so the caller fails closed" {
            # Caught the way Import-OZOPSWindowsUpdate catches it; the exception type is checked, not the message, which Windows localises
            $Thrown = $null
            Try {
                $null = Get-OZOReparsePoint -LiteralPath (Join-Path -Path $script:Real -ChildPath "missing") -Ancestors
            } Catch {
                $Thrown = $_
            }
            $Thrown | Should -Not -BeNullOrEmpty -Because "a folder that can't be read must stop the check"
            # The function raises the original DirectoryNotFoundException or FileNotFoundException (both IOException); a missing function would raise CommandNotFoundException instead
            $Chain = [System.Collections.Generic.List[String]]::new()
            $IOFound = $false
            $Exception = $Thrown.Exception
            While ($null -ne $Exception) {
                $Chain.Add($Exception.GetType().FullName)
                If ($Exception -is [System.IO.IOException]) { $IOFound = $true }
                $Exception = $Exception.InnerException
            }
            $IOFound | Should -BeTrue -Because ("the exception chain should hold a System.IO.IOException, but holds " + ($Chain -join " > "))
        }
        It "LK5 returns both the folder and a parent when both are junctions, folder first" {
            If ($script:TestDriveLink.Count -gt 0) { Set-ItResult -Skipped -Because $script:TestDriveLinkReason }
            $Parent = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("link-" + [Guid]::NewGuid().ToString("N"))
            $null = New-Item -ItemType Junction -Path $Parent -Value $script:Real
            $null = New-Item -ItemType Junction -Path (Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\9.9.9.9") -Value (Join-Path -Path $script:Real -ChildPath "PSWindowsUpdate\2.2.1.5")
            $Folder = Join-Path -Path $Parent -ChildPath "PSWindowsUpdate\9.9.9.9"
            @(Get-OZOReparsePoint -LiteralPath $Folder -Ancestors) | Should -Be @($Folder, $Parent)
        }
    }

    Context "Import-OZOPSWindowsUpdate (D5, M1)" {
        BeforeEach {
            # The all-users module folder stands in for <ProgramFiles>\WindowsPowerShell\Modules
            $script:AllUsers = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath "Modules"
            $script:Base = Join-Path -Path $script:AllUsers -ChildPath "PSWindowsUpdate\2.2.1.5"
            $script:UserBase = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath "Documents\WindowsPowerShell\Modules\PSWindowsUpdate\2.2.1.5"
            $global:OZOModules = @([PSCustomObject]@{ Name = "PSWindowsUpdate"; Version = [Version]"2.2.1.5"; ModuleBase = $script:Base })
            Mock Get-OZOAllUsersModulePath { $script:AllUsers }
            Mock Get-OZOReparsePoint { }
            Mock Get-Module { Microsoft.PowerShell.Core\Get-Module @PesterBoundParameters }
            Mock Get-Module { $global:OZOModules } -ParameterFilter { $ListAvailable -and $Name -eq "PSWindowsUpdate" }
            Mock Test-OZOModuleSignature { [PSCustomObject]@{ Result = "Pass"; Path = "x"; Detail = "ok" } }
            Mock Import-Module { Microsoft.PowerShell.Core\Import-Module @PesterBoundParameters }
            Mock Import-Module { $global:OZOImportWhatIf = [Boolean]$WhatIfPreference } -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        AfterEach {
            Remove-Variable -Name OZOModules, OZOImportWhatIf, OZORealSignatureCheck -Scope Global -ErrorAction SilentlyContinue
        }
        It "IM1 imports the checked 2.2.1.5 folder by its manifest's path" {
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeTrue
            Should -Invoke Test-OZOModuleSignature -Times 1 -Exactly -ParameterFilter { $Path -eq $script:Base -and $Thumbprint -contains "44F9A4D2BB68267E25C23A70F7DE78C112785BC3" }
            Should -Invoke Import-Module -Times 1 -Exactly -ParameterFilter { [String]$Name -eq (Join-Path -Path $script:Base -ChildPath "PSWindowsUpdate.psd1") }
        }
        It "IM2 doesn't import when only another version is installed, and names the install command" {
            $global:OZOModules = @([PSCustomObject]@{ Name = "PSWindowsUpdate"; Version = [Version]"2.2.0.3"; ModuleBase = "C:\x" })
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            # The whole reason, so that the "installed elsewhere only" message (which also says "isn't installed") can't pass
            $Result.Reason | Should -BeExactly "PSWindowsUpdate 2.2.1.5 isn't installed. Install it in an Administrator PowerShell: Install-Module -Name PSWindowsUpdate -RequiredVersion 2.2.1.5 -Repository PSGallery -Scope AllUsers"
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM3 doesn't import a module whose files fail the signature check, and names each file" {
            Mock Test-OZOModuleSignature { [PSCustomObject]@{ Result = "Fail"; Path = "C:\m\PSWindowsUpdate.dll"; Detail = "Status Valid; signer 0000; timestamped True" } }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "failed the signature check, so it wasn't loaded: PSWindowsUpdate\.dll: Status Valid; signer 0000"
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM4 reports an import that fails" {
            Mock Import-Module { throw "bad import" } -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "bad import"
        }
        It "IM5 imports with WhatIf off, so the module's Unblock-File and aliases aren't turned into 'What if' lines" {
            # In a child scope, so that the preference doesn't reach AfterEach
            (& { $WhatIfPreference = $true; Import-OZOPSWindowsUpdate }).Imported | Should -BeTrue
            $global:OZOImportWhatIf | Should -BeFalse
        }
        It "IM6 fails closed when the signature check throws: not imported, with the reason (M71)" {
            Mock Test-OZOModuleSignature { throw "access denied" }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "^Unable to check the signatures of PSWindowsUpdate 2\.2\.1\.5 in .*: access denied$"
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM7 fails closed when the module search throws: not imported, nothing checked" {
            Mock Get-Module { throw "search failed" } -ParameterFilter { $ListAvailable -and $Name -eq "PSWindowsUpdate" }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "^Unable to look for the PSWindowsUpdate module: search failed$"
            Should -Invoke Test-OZOModuleSignature -Times 0 -Exactly
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM8 doesn't use a copy outside the all-users module folder, and names the all-users install command (R2-L1)" {
            $global:OZOModules = @([PSCustomObject]@{ Name = "PSWindowsUpdate"; Version = [Version]"2.2.1.5"; ModuleBase = $script:UserBase })
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -BeLike ("PSWindowsUpdate 2.2.1.5 isn't installed in " + $script:AllUsers + "*" + $script:UserBase + "*Install-Module -Name PSWindowsUpdate -RequiredVersion 2.2.1.5 -Repository PSGallery -Scope AllUsers")
            Should -Invoke Test-OZOModuleSignature -Times 0 -Exactly
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM9 with a copy in the user's Documents listed first, checks and imports the all-users copy (R2-L1, R2-I1)" {
            $global:OZOModules = @([PSCustomObject]@{ Name = "PSWindowsUpdate"; Version = [Version]"2.2.1.5"; ModuleBase = $script:UserBase }, [PSCustomObject]@{ Name = "PSWindowsUpdate"; Version = [Version]"2.2.1.5"; ModuleBase = ($script:Base.ToUpperInvariant() + "\") })
            (Import-OZOPSWindowsUpdate).Imported | Should -BeTrue
            Should -Invoke Test-OZOModuleSignature -Times 1 -Exactly -ParameterFilter { $Path -eq $script:Base }
            Should -Invoke Import-Module -Times 1 -Exactly -ParameterFilter { [String]$Name -eq (Join-Path -Path $script:Base -ChildPath "PSWindowsUpdate.psd1") }
        }
        It "IM10 doesn't use the all-users copy when its folder or a parent is a link or junction (R2-L1)" {
            Mock Get-OZOReparsePoint { Split-Path -Path $script:Base -Parent }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -BeLike ("*isn't loaded, because these folders are links or junctions: " + (Split-Path -Path $script:Base -Parent) + "*Install-Module*")
            Should -Invoke Get-OZOReparsePoint -Times 1 -Exactly -ParameterFilter { $LiteralPath -eq $script:Base -and $Ancestors -eq $true }
            Should -Invoke Test-OZOModuleSignature -Times 0 -Exactly
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM11 fails closed when the folders can't be checked for links" {
            Mock Get-OZOReparsePoint { throw "no access" }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "^Unable to check the folders of PSWindowsUpdate 2\.2\.1\.5 in .*: no access$"
            Should -Invoke Test-OZOModuleSignature -Times 0 -Exactly
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM13 with the real Test-OZOModuleSignature, a signature that can't be read fails the check and names the file (fail closed)" {
            $null = New-Item -ItemType Directory -Path $script:Base -Force
            ForEach ($Name in @("PSWindowsUpdate.dll", "PSWindowsUpdate.psd1", "PSWindowsUpdate.psm1", "PSWindowsUpdate.Format.ps1xml")) { Set-Content -LiteralPath (Join-Path -Path $script:Base -ChildPath $Name) -Value "x" }
            # The module's own function, invoked through its FunctionInfo, past the context's mock (Get-Module is mocked in this context, so Get-Command finds it)
            $global:OZORealSignatureCheck = Get-Command -Name Test-OZOModuleSignature -CommandType Function -Module OZO
            Mock Test-OZOModuleSignature { & $global:OZORealSignatureCheck @PesterBoundParameters }
            Mock -ModuleName OZO Get-AuthenticodeSignature {
                If ((Split-Path -Path $LiteralPath -Leaf) -eq "PSWindowsUpdate.dll") { throw "fake unreadable signature" }
                [PSCustomObject]@{ Status = "Valid"; SignerCertificate = [PSCustomObject]@{ Thumbprint = "44F9A4D2BB68267E25C23A70F7DE78C112785BC3" }; TimeStamperCertificate = [PSCustomObject]@{ Thumbprint = "TS" } }
            }
            $Result = Import-OZOPSWindowsUpdate
            $Result.Imported | Should -BeFalse
            $Result.Reason | Should -Match "failed the signature check, so it wasn't loaded: PSWindowsUpdate\.dll: Unable to read the signature"
            Should -Invoke Get-AuthenticodeSignature -ModuleName OZO -Times 4 -Exactly
            Should -Invoke Import-Module -Times 0 -Exactly -ParameterFilter { [String]$Name -like "*PSWindowsUpdate.psd1" }
        }
        It "IM12 the all-users folder is Program Files\WindowsPowerShell\Modules, from Windows rather than the environment" {
            $Saved = $env:ProgramFiles
            Try {
                $env:ProgramFiles = (Get-OZOTestDriveRoot) + "Elsewhere"
                $Path = & (Get-Item -LiteralPath Function:\Get-OZOAllUsersModulePath).ScriptBlock
                $Path | Should -Be (Join-Path -Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)) -ChildPath "WindowsPowerShell\Modules")
                $Path | Should -Not -BeLike ($env:ProgramFiles + "*")
            } Finally {
                $env:ProgramFiles = $Saved
            }
        }
    }

    Context "Install-OZOWindowsUpdate (MF3, SF4, D5)" {
        BeforeEach {
            Mock Test-OZOUpdateCatalog { $true }
            Mock Import-OZOPSWindowsUpdate { [PSCustomObject]@{ Imported = $true; Reason = "" } }
            # The default search writes one Collection[PSObject] holding one update, the real module's shape; the unary comma keeps it whole
            Mock Get-WindowsUpdate {
                $global:OZOSearchWhatIf = [Boolean]$WhatIfPreference
                $Found = New-Object -TypeName "System.Collections.ObjectModel.Collection[PSObject]"
                $Found.Add([PSCustomObject]@{ KB = "KB1"; Title = "One" })
                , $Found
            }
        }
        AfterEach {
            Remove-Variable -Name OZOSearchWhatIf -Scope Global -ErrorAction SilentlyContinue
        }
        It "IU1 -WhatIf searches, with WhatIf off for the search, and installs nothing" {
            (Install-OZOWindowsUpdate -WhatIf).Status | Should -Be "Skipped"
            Should -Invoke Get-WindowsUpdate -Times 1 -Exactly
            $global:OZOSearchWhatIf | Should -BeFalse
            Should -Invoke Install-WindowsUpdate -Times 0 -Exactly
        }
        It "IU2 result <Result> gives status <Status>" -ForEach @(
            @{ Result = "Installed"; Status = "Succeeded" },
            @{ Result = "InstalledWithErrors"; Status = "Succeeded" },
            @{ Result = "Downloaded"; Status = "Succeeded" },
            @{ Result = "Failed"; Status = "Failed" },
            @{ Result = "Aborted"; Status = "Failed" }
        ) {
            Mock Install-WindowsUpdate { [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = $Result; RebootRequired = $false } }
            (Install-OZOWindowsUpdate).Status | Should -Be $Status
            Should -Invoke Install-WindowsUpdate -Times 1 -Exactly -ParameterFilter { $AcceptAll -and $IgnoreReboot }
        }
        It "IU3 an update that needs a restart sets RestartNeeded" {
            Mock Install-WindowsUpdate { [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Installed"; RebootRequired = $true } }
            $Result = Install-OZOWindowsUpdate
            $Result.RestartNeeded | Should -BeTrue
        }
        It "IU4 a result object without Result or RebootRequired doesn't fail under strict mode" {
            Mock Install-WindowsUpdate { [PSCustomObject]@{ Title = "Odd" } }
            (Install-OZOWindowsUpdate).Status | Should -Be "Succeeded"
        }
        It "IU5 an unusable PSWindowsUpdate stops before the search" {
            Mock Import-OZOPSWindowsUpdate { [PSCustomObject]@{ Imported = $false; Reason = "why" } }
            (Install-OZOWindowsUpdate).Status | Should -Be "Failed"
            Should -Invoke Get-WindowsUpdate -Times 0 -Exactly
            Get-OZOLogText | Should -Match "Unable to check for Windows updates: why"
        }
        # The real Get-WindowsUpdate writes all the updates it found as one Collection[PSObject], not one object per update (lab run, 2026-12-13)
        It "IU6 a search that returns one collection of updates, as the real module does, counts and names each update" {
            Mock Get-WindowsUpdate {
                $Found = New-Object -TypeName "System.Collections.ObjectModel.Collection[PSObject]"
                $Found.Add([PSCustomObject]@{ KB = "KB1"; Title = "One" })
                $Found.Add([PSCustomObject]@{ KB = "KB2"; Title = "Two" })
                # The unary comma keeps the collection as one object; Write-Output -NoEnumerate is ignored in a 5.1 script function
                , $Found
            }
            (Install-OZOWindowsUpdate -WhatIf).Status | Should -Be "Skipped"
            Get-OZOLogText | Should -Match "Found 2 pending Windows updates: KB1 One; KB2 Two\."
        }
        It "IU7 a search that returns an empty collection means no pending updates, and installs nothing (the real module writes nothing then; an empty collection must not count as one update)" {
            Mock Get-WindowsUpdate { , (New-Object -TypeName "System.Collections.ObjectModel.Collection[PSObject]") }
            (Install-OZOWindowsUpdate).Status | Should -Be "Succeeded"
            Get-OZOLogText | Should -Match "Found no pending Windows updates\."
            Should -Invoke Install-WindowsUpdate -Times 0 -Exactly
        }
        # The real Install-WindowsUpdate writes the same update object three times, once per stage: accept, download and install (lab run, 2026-12-13)
        It "IU8 an update written once per stage that failed gives one warning, and the task fails" {
            Mock Install-WindowsUpdate { $Update = [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Failed"; RebootRequired = $false }; $Update; $Update; $Update }
            (Install-OZOWindowsUpdate).Status | Should -Be "Failed"
            @($global:OZOLog | Where-Object { $_ -like "*Unable to install Windows update KB1 One*" }).Count | Should -Be 1
        }
        # Each update keeps its own latest result, so one update's success can't hide another's failure or restart (Contesta's final run, finding 1)
        It "IU9 two updates written once per stage keep their own results: the failed one warns, the installed one doesn't, and the restart isn't lost" {
            Mock Install-WindowsUpdate {
                $One = [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Failed"; RebootRequired = $true }
                $Two = [PSCustomObject]@{ KB = "KB2"; Title = "Two"; Result = "Installed"; RebootRequired = $false }
                $One; $One; $One; $Two; $Two; $Two
            }
            $Result = Install-OZOWindowsUpdate
            $Result.Status | Should -Be "Failed"
            $Result.RestartNeeded | Should -BeTrue
            @($global:OZOLog | Where-Object { $_ -like "*Unable to install Windows update KB1 One*" }).Count | Should -Be 1
            @($global:OZOLog | Where-Object { $_ -like "*KB2*" -and $_ -like "*Unable to install*" }).Count | Should -Be 0
        }
        # The last stage's result is the outcome, even if a future module writes a distinct object per stage (Contesta's final run, finding 2)
        It "IU10 an update written as three distinct stage objects takes the last stage's result" {
            Mock Install-WindowsUpdate {
                [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Accepted"; RebootRequired = $false }
                [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Downloaded"; RebootRequired = $false }
                [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Failed"; RebootRequired = $false }
            }
            (Install-OZOWindowsUpdate).Status | Should -Be "Failed"
            @($global:OZOLog | Where-Object { $_ -like "*Unable to install Windows update KB1 One*" }).Count | Should -Be 1
        }
        # The default search writes the real collection, so this keeps the bare-object shape covered (Contesta's final run, note 3)
        It "IU11 a search that writes one bare update object, not a collection, still counts and names it" {
            Mock Get-WindowsUpdate { [PSCustomObject]@{ KB = "KB1"; Title = "One" } }
            Mock Install-WindowsUpdate { [PSCustomObject]@{ KB = "KB1"; Title = "One"; Result = "Installed"; RebootRequired = $false } }
            (Install-OZOWindowsUpdate).Status | Should -Be "Succeeded"
            Get-OZOLogText | Should -Match "Found 1 pending Windows updates: KB1 One\."
        }
    }

    Context "Test-OZOPendingReboot, through OZO's Get-OZOPendingReboot (D5, SF5, SF6)" {
        BeforeEach {
            # Get-OZOPendingReboot (OZO 1.10.0) reads through these private seams; mocking them runs the real module function
            Mock -ModuleName OZO Test-OZORegistryKeyPresent { $false }
            Mock -ModuleName OZO Get-OZOUpdateAgentRebootRequired { $false }
            Mock -ModuleName OZO Get-OZORegistryValueData { "PC1" } -ParameterFilter { $Name -eq "ComputerName" }
            Mock -ModuleName OZO Get-OZORegistryValueData { $null } -ParameterFilter { $Name -eq "PendingFileRenameOperations" }
        }
        It "PR1 nothing pending" {
            $Result = Test-OZOPendingReboot
            $Result.RestartNeeded | Should -BeFalse
            Get-OZOLogText | Should -Be "Information: No pending reboot detected."
        }
        It "PR2 the Component Based Servicing key counts" {
            Mock -ModuleName OZO Test-OZORegistryKeyPresent { $true } -ParameterFilter { $Path -like "*\Component Based Servicing\RebootPending" }
            $Result = Test-OZOPendingReboot
            @($Result.Signals) | Should -Be @("Component Based Servicing")
            $Result.Task | Should -Be "Pending reboot"
            $Result.Status | Should -Be "Succeeded"
            $Result.RestartNeeded | Should -BeTrue
            Get-OZOLogText | Should -Be "Warning: Detected a pending reboot: Component Based Servicing."
        }
        It "PR3 the agent's RebootRequired counts, and the registry key isn't read then" {
            Mock -ModuleName OZO Get-OZOUpdateAgentRebootRequired { $true }
            @((Test-OZOPendingReboot).Signals) | Should -Be @("Windows Update")
            Should -Invoke Test-OZORegistryKeyPresent -ModuleName OZO -Times 0 -Exactly -ParameterFilter { $Path -like "*\Auto Update\RebootRequired" }
        }
        It "PR4 when the agent can't be asked, the Windows Update key is the fallback" {
            Mock -ModuleName OZO Get-OZOUpdateAgentRebootRequired { throw "no agent" }
            (Test-OZOPendingReboot).RestartNeeded | Should -BeFalse
            Mock -ModuleName OZO Test-OZORegistryKeyPresent { $true } -ParameterFilter { $Path -like "*\Auto Update\RebootRequired" }
            @((Test-OZOPendingReboot).Signals) | Should -Be @("Windows Update")
        }
        It "PR5 a pending rename counts; the same name doesn't" {
            Mock -ModuleName OZO Get-OZORegistryValueData { "PC2" } -ParameterFilter { $Name -eq "ComputerName" -and $Path -like "*\ComputerName\ComputerName" }
            @((Test-OZOPendingReboot).Signals) | Should -Be @("Computer rename")
        }
        It "PR6 pending file rename operations are logged, never counted; an empty list isn't logged (SF5)" -ForEach @(@{ Value = @("\??\C:\x", ""); Logged = $true }, @{ Value = @("", ""); Logged = $false }, @{ Value = @(); Logged = $false }) {
            Mock -ModuleName OZO Get-OZORegistryValueData { $Value } -ParameterFilter { $Name -eq "PendingFileRenameOperations" }
            (Test-OZOPendingReboot).RestartNeeded | Should -BeFalse
            (Get-OZOLogText) -match "PendingFileRenameOperations" | Should -Be $Logged
        }
        It "PR7 names every signal, comma-separated, in the order CBS, Windows Update, rename" {
            Mock -ModuleName OZO Test-OZORegistryKeyPresent { $true } -ParameterFilter { $Path -like "*\Component Based Servicing\RebootPending" }
            Mock -ModuleName OZO Get-OZOUpdateAgentRebootRequired { $true }
            Mock -ModuleName OZO Get-OZORegistryValueData { "PC2" } -ParameterFilter { $Name -eq "ComputerName" -and $Path -like "*\ComputerName\ComputerName" }
            @((Test-OZOPendingReboot).Signals) | Should -Be @("Component Based Servicing", "Windows Update", "Computer rename")
            Get-OZOLogText | Should -Be "Warning: Detected a pending reboot: Component Based Servicing, Windows Update, Computer rename."
        }
        It "PR8 passes -Verbose on to the module, so the agent's failure still reaches the verbose stream (1.1.0 wrote it from the script)" {
            Mock -ModuleName OZO Get-OZOUpdateAgentRebootRequired { throw "no agent" }
            $Verbose = @(& { Test-OZOPendingReboot -Verbose } 4>&1 | Where-Object { $_ -is [System.Management.Automation.VerboseRecord] } | ForEach-Object { $_.Message })
            $Verbose | Should -Contain "Unable to ask the Windows Update Agent whether a restart is needed: no agent"
            $Quiet = @(& { Test-OZOPendingReboot } 4>&1 | Where-Object { $_ -is [System.Management.Automation.VerboseRecord] })
            $Quiet | Should -BeNullOrEmpty
        }
    }

    Context "Restart-OZOComputer (SF12)" {
        It "RC1 restarts with Force and returns true" {
            Mock Restart-Computer { }
            Restart-OZOComputer | Should -BeTrue
            Should -Invoke Restart-Computer -Times 1 -Exactly -ParameterFilter { $Force }
        }
        It "RC2 returns false and logs an error when the restart fails" {
            Mock Restart-Computer { throw "denied" }
            Restart-OZOComputer | Should -BeFalse
            Get-OZOLogText | Should -Match "Error: Unable to restart the computer: denied"
        }
        It "RC3 -WhatIf doesn't restart" {
            # The "What if:" line goes straight to the host, past every redirection, and names $env:COMPUTERNAME; a stand-in name keeps the real host out of the test record
            $RealName = $env:COMPUTERNAME
            Try {
                $env:COMPUTERNAME = "OZO-TEST-HOST"
                Restart-OZOComputer -WhatIf | Should -BeTrue
            } Finally {
                $env:COMPUTERNAME = $RealName
            }
            Should -Invoke Restart-Computer -Times 0 -Exactly
        }
    }

    Context "Invoke-OZOSupportDoctor (MF1, MF6, MF7, D5)" {
        BeforeEach {
            Mock Test-OZOInteractiveSession { $true }
            ForEach ($Pair in @(@("Test-OZODiskFreeSpace", "Disk free space"), @("Repair-OZOWindowsImage", "DISM"), @("Invoke-OZOSystemFileCheck", "SFC"), @("Clear-OZODnsCache", "DNS cache"), @("Update-OZOGroupPolicy", "Group Policy"), @("Install-OZOWindowsUpdate", "Windows updates"), @("Test-OZOPendingReboot", "Pending reboot"))) {
                Mock $Pair[0] ([ScriptBlock]::Create('New-OZOTaskResult -Task "' + $Pair[1] + '" -Status "Succeeded"'))
            }
            Mock Reset-OZONetworkAdapter { New-OZOTaskResult -Task "Network adapters" -Status "Succeeded" }
            Mock Restart-OZOComputer { $true }
        }
        It "ID1 refuses a non-interactive session before any task and any restart" {
            Mock Test-OZOInteractiveSession { $false }
            Invoke-OZOSupportDoctor -Reboot $true -SkipNetworkAdapterReset $false | Should -Be 1
            Should -Invoke Test-OZODiskFreeSpace -Times 0 -Exactly
            Should -Invoke Restart-OZOComputer -Times 0 -Exactly
        }
        It "ID2 passes SkipNetworkAdapterReset on to the adapter task" {
            Invoke-OZOSupportDoctor -Reboot $false -SkipNetworkAdapterReset $true | Should -Be 0
            Should -Invoke Reset-OZONetworkAdapter -Times 1 -Exactly -ParameterFilter { $Skip -eq $true }
        }
        It "ID3 stray output from a task doesn't change the exit code" {
            Mock Clear-OZODnsCache { "stray text"; 42; New-OZOTaskResult -Task "DNS cache" -Status "Succeeded" }
            Invoke-OZOSupportDoctor -Reboot $false -SkipNetworkAdapterReset $false | Should -Be 0
        }
        It "ID4 a task that returns no result counts as failed, and the later tasks still run" {
            Mock Clear-OZODnsCache { }
            Invoke-OZOSupportDoctor -Reboot $false -SkipNetworkAdapterReset $false | Should -Be 1
            Get-OZOLogText | Should -Match "The DNS cache task returned no result"
            Should -Invoke Test-OZOPendingReboot -Times 1 -Exactly
        }
        It "ID5 -Reboot restarts even after a failed task, and the run exits 1 (D5: -Reboot stays unconditional)" {
            Mock Invoke-OZOSystemFileCheck { New-OZOTaskResult -Task "SFC" -Status "Failed" }
            Invoke-OZOSupportDoctor -Reboot $true -SkipNetworkAdapterReset $false | Should -Be 1
            Should -Invoke Restart-OZOComputer -Times 1 -Exactly
        }
        It "ID6 a Warning or Skipped task doesn't fail the run" {
            Mock Test-OZODiskFreeSpace { New-OZOTaskResult -Task "Disk free space" -Status "Warning" }
            Mock Update-OZOGroupPolicy { New-OZOTaskResult -Task "Group Policy" -Status "Skipped" }
            Invoke-OZOSupportDoctor -Reboot $false -SkipNetworkAdapterReset $false | Should -Be 0
        }
    }
}
