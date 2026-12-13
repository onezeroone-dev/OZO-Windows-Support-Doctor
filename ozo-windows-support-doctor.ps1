#Requires -RunAsAdministrator
#Requires -Version 5.1
#Requires -PSEdition Desktop
#Requires -Modules OZOLogger

<#PSScriptInfo
    .VERSION 1.1.0
    .GUID 33232476-5644-44d8-ae63-e3739af537a6
    .AUTHOR Andy Lievertz <alievertz@onezeroone.dev>
    .COMPANYNAME One Zero One
    .COPYRIGHT Copyright (C) 2025-2026 Andy Lievertz. Released under the GNU General Public License, version 2 only (GPL-2.0-only).
    .TAGS
    .LICENSEURI https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor/blob/main/LICENSE
    .PROJECTURI https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor
    .ICONURI
    .EXTERNALMODULEDEPENDENCIES
    .REQUIREDSCRIPTS
    .EXTERNALSCRIPTDEPENDENCIES
    .RELEASENOTES https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor/blob/main/CHANGELOG.md
#>

<#
    .SYNOPSIS
    Runs routine Windows maintenance tasks on the local computer, and optionally restarts it.
    .DESCRIPTION
    The ozo-windows-support-doctor script runs a series of routine Windows maintenance tasks on the local computer, and restarts the computer when you use the Reboot parameter. In order, it checks free disk space, repairs the Windows component store (DISM RestoreHealth), repairs system files (SFC), flushes the DNS cache, disables and re-enables each active physical network adapter, refreshes Group Policy on domain-joined computers, installs pending Windows updates, and checks whether a restart is pending. A task that fails doesn't stop the tasks after it.
    .PARAMETER Reboot
    Restarts the computer after the maintenance tasks finish, whether or not a restart is pending.
    .PARAMETER SkipNetworkAdapterReset
    Leaves the network adapters alone. Without it, each active physical network adapter is disabled and re-enabled, except in a Remote Desktop session, where the reset is skipped with a warning.
    .PARAMETER WhatIf
    Shows what the script would change, without changing anything. The script still reads the computer's state and logs its messages.
    .PARAMETER Confirm
    Prompts you for confirmation before each maintenance task that changes the computer.
    .EXAMPLE
    ozo-windows-support-doctor
    Runs the maintenance tasks, and recommends a restart when one is pending.
    .EXAMPLE
    ozo-windows-support-doctor -Reboot
    Runs the maintenance tasks, then restarts the computer.
    .EXAMPLE
    ozo-windows-support-doctor -SkipNetworkAdapterReset
    Runs the maintenance tasks without disabling and re-enabling the network adapters.
    .EXAMPLE
    ozo-windows-support-doctor -WhatIf
    Shows which maintenance tasks would change the computer, and which Windows updates would be installed, without changing anything.
    .INPUTS
    None. You can't pipe objects to this script.
    .OUTPUTS
    None. The script writes its messages to the event log, and to the console in an interactive session. It exits with 0 when every task succeeded or was skipped and no restart is pending (or the Reboot parameter was used), 1 when a task failed, the restart couldn't be started or the script refused to run, and 3010 when no task failed and a restart is pending but the Reboot parameter wasn't used.
    .LINK
    https://github.com/onezeroone-dev/OZO-Windows-Support-Doctor/blob/main/README.md
    .NOTES
    Run this script in an interactive Administrator Windows PowerShell 5.1 session; in a session that isn't interactive, it refuses to run and exits with 1. Installing updates needs version 2.2.1.5 of the PSWindowsUpdate module, installed for all users and signed by its publisher; when it's missing or fails that check, the other tasks still run and the script exits with 1. When the One Zero One Windows event log provider is available, messages are written to Applications and Services > One Zero One > Operational. Otherwise, messages are written to the Microsoft > Windows > PowerShell > Operational provider with event ID 4100.

    Copyright (C) 2025-2026 Andy Lievertz. SPDX-License-Identifier: GPL-2.0-only. This program is free software; you can redistribute it and/or modify it under the terms of the GNU General Public License version 2 as published by the Free Software Foundation. It is distributed in the hope that it will be useful, but WITHOUT ANY WARRANTY; without even the implied warranty of MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE. See https://www.gnu.org/licenses/old-licenses/gpl-2.0.html for details.
#>

# Parameters
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
Param (
    [Parameter(Mandatory = $false, HelpMessage = "Restarts the computer after the maintenance tasks finish, whether or not a restart is pending.")][Switch]$Reboot,
    [Parameter(Mandatory = $false, HelpMessage = "Leaves the network adapters alone.")][Switch]$SkipNetworkAdapterReset
)
# Use strict mode to catch uninitialized variables and missing properties
Set-StrictMode -Version Latest

# FUNCTIONS
# Write-OZOLog function
Function Write-OZOLog {
    <#
        .SYNOPSIS
        Writes a message to the event log through OZOLogger, and to the console in an interactive session.
        .PARAMETER Message
        Specifies the message to write.
        .PARAMETER Level
        Specifies the message's level: Information, Warning or Error. The default is Information.
    #>
    # Parameters
    [CmdletBinding()]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Message,
        [Parameter(Mandatory = $false)][ValidateSet("Information", "Warning", "Error")][String] $Level = "Information"
    )
    # Try to write the message with an OZOLogger object
    Try {
        $Logger = New-OZOLogger
        $Logger.Write($Message, $Level)
        # Success
    } Catch {
        # Failure; warn rather than fail the task that was logging
        Write-Warning -Message ("Unable to write to the event log: " + $Message)
    }
}

# Get-OZOPropertyValue function
Function Get-OZOPropertyValue {
    <#
        .SYNOPSIS
        Returns the value of an object's property, or $null when the object or the property doesn't exist, without failing under strict mode.
        .PARAMETER InputObject
        Specifies the object.
        .PARAMETER Name
        Specifies the property's name.
    #>
    # Parameters
    [CmdletBinding()]
    Param (
        [Parameter(Mandatory = $true)][AllowNull()][Object] $InputObject,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Name
    )
    # Determine if there is no object
    If ($null -eq $InputObject) {
        # No object; return nothing
        return $null
    }
    # Get the property
    $Property = $InputObject.PSObject.Properties[$Name]
    # Determine if the property doesn't exist
    If ($null -eq $Property) {
        # Property doesn't exist; return nothing
        return $null
    }
    # Return the property's value
    return $Property.Value
}

# New-OZOTaskResult function
Function New-OZOTaskResult {
    <#
        .SYNOPSIS
        Returns the result of one maintenance task.
        .PARAMETER Task
        Specifies the task's name.
        .PARAMETER Status
        Specifies the task's status: Succeeded, Skipped, Warning or Failed. Only Failed changes the exit code.
        .PARAMETER RestartNeeded
        Specifies whether the task found that a restart is needed.
        .PARAMETER Signals
        Specifies what showed that a restart is needed.
    #>
    # Parameters
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Creates an object in memory only; it changes nothing on the computer.')]
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Task,
        [Parameter(Mandatory = $true)][ValidateSet("Succeeded", "Skipped", "Warning", "Failed")][String] $Status,
        [Parameter(Mandatory = $false)][Boolean] $RestartNeeded = $false,
        [Parameter(Mandatory = $false)][AllowEmptyCollection()][String[]] $Signals = @()
    )
    # Return the result
    return [PSCustomObject]@{
        Task          = $Task
        Status        = $Status
        RestartNeeded = $RestartNeeded
        Signals       = @($Signals)
    }
}

# Test-OZOInteractiveSession function
Function Test-OZOInteractiveSession {
    <#
        .SYNOPSIS
        Returns true when the session is user-interactive.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param ()
    # Return whether the session is user-interactive
    return [Environment]::UserInteractive
}

# Test-OZORemoteDesktopSession function
Function Test-OZORemoteDesktopSession {
    <#
        .SYNOPSIS
        Returns true when this session is a Remote Desktop session.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param ()
    # Return whether the session name starts with RDP-
    return ([String]$env:SESSIONNAME -like "RDP-*")
}

# Test-OZOWow64Process function
Function Test-OZOWow64Process {
    <#
        .SYNOPSIS
        Returns true when this is a 32-bit process on 64-bit Windows.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param ()
    # Return true when the operating system is 64-bit and this process isn't
    return ([Environment]::Is64BitOperatingSystem -eq $true -and [Environment]::Is64BitProcess -eq $false)
}

# Get-OZORelaunchArgument function
Function Get-OZORelaunchArgument {
    <#
        .SYNOPSIS
        Builds the command line that runs this script again in 64-bit Windows PowerShell, with the same switches.
        .DESCRIPTION
        Passes on -Reboot, -SkipNetworkAdapterReset, -WhatIf, -Confirm, -Verbose and -Debug when they are set; a switch set to false is the default, so it is left out. Passes on -NonInteractive when this host was started with it. Quotes the script path, which Windows doesn't allow to contain a double quote.
        .PARAMETER ScriptPath
        Specifies the full path of this script.
        .PARAMETER BoundParameters
        Specifies this script's $PSBoundParameters.
        .PARAMETER HostArgument
        Specifies this host's command-line arguments. The default is [Environment]::GetCommandLineArgs().
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $ScriptPath,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Hashtable] $BoundParameters,
        [Parameter(Mandatory = $false)][AllowEmptyCollection()][String[]] $HostArgument = [Environment]::GetCommandLineArgs()
    )
    # Start with the execution policy; the operator already chose to run this file, so the relaunch bypasses only the process-level policy for the same file
    [System.Collections.Generic.List[String]] $Arguments = @("-NoProfile", "-ExecutionPolicy", "Bypass")
    # Determine if this host was started with -NonInteractive (any prefix from -noni up)
    If (@($HostArgument | Where-Object { $_ -match '^[-/]noni(n|nt|nte|nter|ntera|nterac|nteract|nteracti|nteractiv|nteractive)?$' }).Count -gt 0) {
        # Host was started with -NonInteractive; pass it on
        $Arguments.Add("-NonInteractive")
    }
    # Add the script path, quoted
    $Arguments.Add("-File")
    $Arguments.Add(('"' + $ScriptPath + '"'))
    # Iterate over the switches this script passes on
    ForEach ($Name in @("Reboot", "SkipNetworkAdapterReset", "WhatIf", "Confirm", "Verbose", "Debug")) {
        # Determine if the switch is set
        If ($BoundParameters.ContainsKey($Name) -eq $true -and [Boolean]$BoundParameters[$Name] -eq $true) {
            # Switch is set; pass it on
            $Arguments.Add("-" + $Name)
        }
    }
    # Return the arguments as one command line
    return ($Arguments -join " ")
}

# Invoke-OZOProcess function
Function Invoke-OZOProcess {
    <#
        .SYNOPSIS
        Starts a program in this console, waits for it and returns its exit code.
        .PARAMETER FilePath
        Specifies the program to start.
        .PARAMETER Arguments
        Specifies the program's command line, quoted as the program expects.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Int32])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $FilePath,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Arguments
    )
    # Start without the shell, so the child shares this console and inherits this environment; Start-Process -Wait would lose the exit code
    $StartInfo = New-Object -TypeName System.Diagnostics.ProcessStartInfo -ArgumentList $FilePath, $Arguments
    $StartInfo.UseShellExecute = $false
    $Process = [System.Diagnostics.Process]::Start($StartInfo)
    # Try to wait for the program to finish
    Try {
        $Process.WaitForExit()
        # Success; return its exit code
        return [Int32]$Process.ExitCode
    } Finally {
        # Release the process
        $Process.Dispose()
    }
}

# Invoke-OZO64BitRelaunch function
Function Invoke-OZO64BitRelaunch {
    <#
        .SYNOPSIS
        Runs this script again in 64-bit Windows PowerShell and returns that run's exit code.
        .DESCRIPTION
        From 32-bit PowerShell on 64-bit Windows, System32 points at the 32-bit folder and some maintenance cmdlets aren't available. The relaunch uses Sysnative, which reaches the 64-bit System32 from a 32-bit process. An environment variable marks the child, so that a child that is somehow still 32-bit fails instead of relaunching again. Returns 1 when the relaunch can't run.
        .PARAMETER ScriptPath
        Specifies the full path of this script.
        .PARAMETER BoundParameters
        Specifies this script's $PSBoundParameters.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Int32])]
    Param (
        [Parameter(Mandatory = $true)][AllowEmptyString()][String] $ScriptPath,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][Hashtable] $BoundParameters
    )
    # Determine if this process is already a relaunch
    If ([Environment]::GetEnvironmentVariable("OZO_WSD_RELAUNCHED", "Process") -eq "1") {
        # Process is a relaunch and still 32-bit; log an error
        Write-OZOLog -Message "Still running in 32-bit PowerShell after relaunching; run this script from 64-bit Windows PowerShell." -Level "Error"
        # Return
        return 1
    }
    # Determine if there is no script file to run again
    If ([String]::IsNullOrEmpty($ScriptPath) -eq $true -or (Test-Path -LiteralPath $ScriptPath -PathType Leaf) -eq $false) {
        # There is no script file; log an error
        Write-OZOLog -Message "Running in 32-bit PowerShell on 64-bit Windows, and the script file can't be found to relaunch it; run it from 64-bit Windows PowerShell." -Level "Error"
        # Return
        return 1
    }
    # Set the path of 64-bit Windows PowerShell; Sysnative exists only for 32-bit processes, where it reaches the 64-bit System32
    [String] $PowerShell = Join-Path -Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::Windows)) -ChildPath "Sysnative\WindowsPowerShell\v1.0\powershell.exe"
    # Log the relaunch
    Write-OZOLog -Message "Running in 32-bit PowerShell on 64-bit Windows; relaunching in 64-bit Windows PowerShell." -Level "Information"
    # Mark the child as a relaunch; process scope only, and removed again afterwards
    [Environment]::SetEnvironmentVariable("OZO_WSD_RELAUNCHED", "1", "Process")
    # Try to run this script in 64-bit Windows PowerShell
    Try {
        [Int32] $ExitCode = Invoke-OZOProcess -FilePath $PowerShell -Arguments (Get-OZORelaunchArgument -ScriptPath $ScriptPath -BoundParameters $BoundParameters)
        # Success
    } Catch {
        # Failure; log an error
        Write-OZOLog -Message ("Unable to start " + $PowerShell + "; run this script from 64-bit Windows PowerShell. " + $_.Exception.Message) -Level "Error"
        # Return
        return 1
    } Finally {
        # Remove the relaunch mark
        [Environment]::SetEnvironmentVariable("OZO_WSD_RELAUNCHED", $null, "Process")
    }
    # Log the child's exit code
    Write-OZOLog -Message ("64-bit Windows PowerShell finished with exit code " + $ExitCode + ".") -Level "Information"
    # Return
    return $ExitCode
}

# Get-OZOSystemPath function
Function Get-OZOSystemPath {
    <#
        .SYNOPSIS
        Returns the System32 folder, from Windows rather than from the process environment, which unelevated code can change.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ()
    # Return the System32 folder
    return [Environment]::SystemDirectory
}

# Get-OZOSystemDrive function
Function Get-OZOSystemDrive {
    <#
        .SYNOPSIS
        Returns the drive Windows is installed on, such as C:, from Windows rather than from the process environment.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ()
    # Return the root of the System32 folder without its backslash
    return ([System.IO.Path]::GetPathRoot([Environment]::SystemDirectory)).TrimEnd("\")
}

# Test-OZORegistryKey function
Function Test-OZORegistryKey {
    <#
        .SYNOPSIS
        Returns true when a registry key exists.
        .PARAMETER Path
        Specifies the key, such as HKLM:\SOFTWARE\Example.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Path
    )
    # Return whether the key exists
    return (Test-Path -LiteralPath $Path -PathType Container)
}

# Get-OZORegistryValue function
Function Get-OZORegistryValue {
    <#
        .SYNOPSIS
        Returns a registry value's data, or nothing when the key or the value doesn't exist.
        .PARAMETER Path
        Specifies the key, such as HKLM:\SOFTWARE\Example.
        .PARAMETER Name
        Specifies the value's name.
    #>
    # Parameters
    [CmdletBinding()]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Path,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Name
    )
    # Determine if the key doesn't exist
    If ((Test-Path -LiteralPath $Path -PathType Container) -eq $false) {
        # Key doesn't exist; return nothing
        return $null
    }
    # Return the value's data; GetValue returns $null for a value that doesn't exist, so no exception is needed
    return (Get-Item -LiteralPath $Path -ErrorAction Stop).GetValue($Name)
}

# Get-OZOUpdateRebootRequired function
Function Get-OZOUpdateRebootRequired {
    <#
        .SYNOPSIS
        Returns whether the Windows Update Agent reports that a restart is needed to finish installing or removing updates. Throws when the agent can't be asked.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param ()
    # Return the agent's RebootRequired property
    return [Boolean](New-Object -ComObject "Microsoft.Update.SystemInfo").RebootRequired
}

# Test-OZODiskFreeSpace function
Function Test-OZODiskFreeSpace {
    <#
        .SYNOPSIS
        Logs the free space on each local fixed disk, and warns when it is low.
        .DESCRIPTION
        Warns when the system drive has less than 20 GB or less than 10 percent free, or another fixed drive has less than 5 GB or less than 10 percent free. Low space is a warning only; it doesn't fail the run. A drive that reports no size, such as a locked BitLocker volume, is skipped with a warning.
        .PARAMETER SystemMinimumBytes
        Specifies the free space below which the system drive gets a warning. The default is 20 GB.
        .PARAMETER OtherMinimumBytes
        Specifies the free space below which another fixed drive gets a warning. The default is 5 GB.
        .PARAMETER MinimumPercent
        Specifies the free percentage below which any fixed drive gets a warning. The default is 10.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)][Int64] $SystemMinimumBytes = 20GB,
        [Parameter(Mandatory = $false)][Int64] $OtherMinimumBytes = 5GB,
        [Parameter(Mandatory = $false)][Double] $MinimumPercent = 10
    )
    # Try to get the local fixed disks
    Try {
        $Disks = @(Get-CimInstance -ClassName Win32_LogicalDisk -Filter "DriveType = 3" -ErrorAction Stop)
        # Success
    } Catch {
        # Failure; warn, because the check is informational
        Write-OZOLog -Message ("Unable to read disk free space: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Disk free space" -Status "Warning")
    }
    # Determine if there are no fixed disks
    If ($Disks.Count -eq 0) {
        # No fixed disks; log it
        Write-OZOLog -Message "Found no local fixed disks to check." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "Disk free space" -Status "Succeeded")
    }
    # Get the system drive, and set the status until a disk needs a warning
    [String] $SystemDrive = Get-OZOSystemDrive
    [String] $Status = "Succeeded"
    # Iterate over the disks
    ForEach ($Disk in $Disks) {
        # Get the disk's name, size and free space
        [String] $Name = Get-OZOPropertyValue -InputObject $Disk -Name "DeviceID"
        $Size = Get-OZOPropertyValue -InputObject $Disk -Name "Size"
        $Free = Get-OZOPropertyValue -InputObject $Disk -Name "FreeSpace"
        # Determine if the disk reports no usable size
        If ($null -eq $Size -or [UInt64]$Size -eq 0 -or $null -eq $Free) {
            # Disk reports no size, so dividing would fail; warn and skip it
            Write-OZOLog -Message ("Drive " + $Name + " reports no size (it may be locked or unformatted); skipping it.") -Level "Warning"
            $Status = "Warning"
            Continue
        }
        # Calculate the free and total space in gigabytes and the free percentage
        [Decimal] $FreeGB = [Math]::Round(([Double]$Free / 1GB), 2)
        [Decimal] $TotalGB = [Math]::Round(([Double]$Size / 1GB), 2)
        [Decimal] $FreePercent = [Math]::Round((([Double]$Free / [Double]$Size) * 100), 2)
        # Set the absolute minimum for this disk
        [Int64] $Minimum = $OtherMinimumBytes
        # Determine if this is the system drive
        If ($Name -eq $SystemDrive) {
            # System drive; use its stricter minimum
            $Minimum = $SystemMinimumBytes
        }
        # Determine if the free space is below the percentage or the absolute minimum
        If ($FreePercent -lt $MinimumPercent -or [Double]$Free -lt [Double]$Minimum) {
            # Free space is low; warn
            Write-OZOLog -Message ("Drive " + $Name + " has low free space: " + $FreeGB + " GB free of " + $TotalGB + " GB (" + $FreePercent + "%).") -Level "Warning"
            $Status = "Warning"
        } Else {
            # Free space is enough; log it
            Write-OZOLog -Message ("Drive " + $Name + " has " + $FreeGB + " GB free of " + $TotalGB + " GB (" + $FreePercent + "%).") -Level "Information"
        }
    }
    # Return
    return (New-OZOTaskResult -Task "Disk free space" -Status $Status)
}

# Repair-OZOWindowsImage function
Function Repair-OZOWindowsImage {
    <#
        .SYNOPSIS
        Repairs the Windows component store with DISM RestoreHealth, without restarting.
        .DESCRIPTION
        Runs before SFC, which repairs system files from the component store. Fails when the image isn't Healthy afterwards; reports a needed restart in the result.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param ()
    # Log the start of the task
    Write-OZOLog -Message "Attempting to repair Windows (DISM)." -Level "Information"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess("Windows component store", "Repair (DISM RestoreHealth)") -eq $false) {
        # Operator declined, or this is -WhatIf; skip the task
        return (New-OZOTaskResult -Task "DISM" -Status "Skipped")
    }
    # Try to repair Windows (DISM); NoRestart stops it from asking for a restart before the other tasks run
    Try {
        $Image = Repair-WindowsImage -Online -RestoreHealth -NoRestart -ErrorAction Stop | Select-Object -Last 1
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to repair Windows (DISM): " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "DISM" -Status "Failed")
    }
    # Get the image's health and whether a restart is needed, and start with no signals
    [String] $State = Get-OZOPropertyValue -InputObject $Image -Name "ImageHealthState"
    [Boolean] $Restart = [Boolean](Get-OZOPropertyValue -InputObject $Image -Name "RestartNeeded")
    [String[]] $Signals = @()
    # Determine if DISM needs a restart to finish
    If ($Restart -eq $true) {
        # Restart needed; log it
        Write-OZOLog -Message "DISM needs a restart to finish the repair." -Level "Information"
        $Signals = @("DISM")
    }
    # Determine if the image is healthy
    If ($State -eq "Healthy") {
        # Image is healthy; log success
        Write-OZOLog -Message "Repaired Windows (DISM)." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "DISM" -Status "Succeeded" -RestartNeeded $Restart -Signals $Signals)
    }
    # Image isn't healthy; warn
    Write-OZOLog -Message ("Unable to repair Windows (DISM): the image health state is " + $State + ".") -Level "Warning"
    # Return
    return (New-OZOTaskResult -Task "DISM" -Status "Failed" -RestartNeeded $Restart -Signals $Signals)
}

# Invoke-OZOSystemFileCheck function
Function Invoke-OZOSystemFileCheck {
    <#
        .SYNOPSIS
        Scans and repairs Windows system files with sfc /scannow, and fails when SFC exits with a code other than 0.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param ()
    # Log the start of the task
    Write-OZOLog -Message "Attempting to repair Windows (SFC)." -Level "Information"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess("Windows system files", "Scan and repair (sfc /scannow)") -eq $false) {
        # Operator declined, or this is -WhatIf; skip the task
        return (New-OZOTaskResult -Task "SFC" -Status "Skipped")
    }
    # Try to repair Windows (SFC)
    Try {
        [Int32] $ExitCode = Invoke-OZOProcess -FilePath (Join-Path -Path (Get-OZOSystemPath) -ChildPath "sfc.exe") -Arguments "/scannow"
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to repair Windows (SFC): " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "SFC" -Status "Failed")
    }
    # Determine if SFC reported a problem
    If ($ExitCode -ne 0) {
        # SFC reported a problem; warn
        Write-OZOLog -Message ("Unable to repair Windows (SFC): sfc.exe finished with exit code " + $ExitCode + ". Details are in %windir%\Logs\CBS\CBS.log.") -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "SFC" -Status "Failed")
    }
    # SFC succeeded; log it
    Write-OZOLog -Message "Repaired Windows (SFC)." -Level "Information"
    # Return
    return (New-OZOTaskResult -Task "SFC" -Status "Succeeded")
}

# Clear-OZODnsCache function
Function Clear-OZODnsCache {
    <#
        .SYNOPSIS
        Flushes the DNS client cache.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param ()
    # Log the start of the task
    Write-OZOLog -Message "Flushing DNS cache." -Level "Information"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess("DNS client cache", "Clear") -eq $false) {
        # Operator declined, or this is -WhatIf; skip the task
        return (New-OZOTaskResult -Task "DNS cache" -Status "Skipped")
    }
    # Try to flush the DNS cache; the operator already confirmed, so the cmdlet doesn't ask again
    Try {
        Clear-DnsClientCache -Confirm:$false -ErrorAction Stop
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to flush the DNS cache: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "DNS cache" -Status "Failed")
    }
    # Log success
    Write-OZOLog -Message "Flushed DNS cache." -Level "Information"
    # Return
    return (New-OZOTaskResult -Task "DNS cache" -Status "Succeeded")
}

# Wait-OZONetworkAdapter function
Function Wait-OZONetworkAdapter {
    <#
        .SYNOPSIS
        Waits until a network adapter reports Up, and returns false when it doesn't within the time limit.
        .PARAMETER Name
        Specifies the adapter's name.
        .PARAMETER TimeoutSeconds
        Specifies how long to wait. The default is 60 seconds.
        .PARAMETER IntervalSeconds
        Specifies how long to wait between checks. The default is 2 seconds.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Name,
        [Parameter(Mandatory = $false)][ValidateRange(0, 3600)][Int32] $TimeoutSeconds = 60,
        [Parameter(Mandatory = $false)][ValidateRange(1, 60)][Int32] $IntervalSeconds = 2
    )
    # Count the seconds waited, so the loop ends without reading the clock
    [Int32] $Waited = 0
    # Loop until the adapter is up or the time is up
    While ($true) {
        # Try to get the adapter's status
        Try {
            $Adapter = Get-NetAdapter -Name $Name -ErrorAction Stop | Select-Object -First 1
            # Determine if the adapter is up
            If ($null -ne $Adapter -and $Adapter.Status -eq "Up") {
                # Adapter is up; return
                return $true
            }
        } Catch {
            # Failure; the adapter may still be coming back, so check again
            Write-Verbose -Message ("Unable to read the status of " + $Name + ": " + $_.Exception.Message)
        }
        # Determine if the time is up
        If ($Waited -ge $TimeoutSeconds) {
            # Time is up; return
            return $false
        }
        # Wait before checking again
        Start-Sleep -Seconds $IntervalSeconds
        $Waited += $IntervalSeconds
    }
}

# Reset-OZONetworkAdapter function
Function Reset-OZONetworkAdapter {
    <#
        .SYNOPSIS
        Renews the DHCP lease of each active physical network adapter, then disables and re-enables it.
        .DESCRIPTION
        Touches only physical adapters (Get-NetAdapter -Physical): never Hyper-V, VPN or other virtual adapters. Skipped with a warning in a Remote Desktop session, because a failed re-enable would leave the computer unreachable. A re-enable that fails is tried once more, then logged as an error. After re-enabling, waits up to TimeoutSeconds for the adapter to report Up, so the tasks that follow have a network.
        .PARAMETER Skip
        Specifies whether the operator asked to leave the adapters alone (SkipNetworkAdapterReset).
        .PARAMETER TimeoutSeconds
        Specifies how long to wait for each adapter to come back. The default is 60 seconds.
        .PARAMETER IntervalSeconds
        Specifies how long to wait between checks, and before trying a failed re-enable again. The default is 2 seconds.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)][Boolean] $Skip = $false,
        [Parameter(Mandatory = $false)][ValidateRange(0, 3600)][Int32] $TimeoutSeconds = 60,
        [Parameter(Mandatory = $false)][ValidateRange(1, 60)][Int32] $IntervalSeconds = 2
    )
    # Determine if the operator asked to leave the adapters alone
    If ($Skip -eq $true) {
        # Operator asked to skip; log it
        Write-OZOLog -Message "Skipping the network adapter reset (SkipNetworkAdapterReset)." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "Network adapters" -Status "Skipped")
    }
    # Determine if this is a Remote Desktop session
    If ((Test-OZORemoteDesktopSession) -eq $true) {
        # Remote Desktop session; warn and skip
        Write-OZOLog -Message "Skipping the network adapter reset in a Remote Desktop session, because a failed re-enable would leave the computer unreachable. Run the script at the console to reset the adapters, or use SkipNetworkAdapterReset." -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Network adapters" -Status "Skipped")
    }
    # Log the start of the task
    Write-OZOLog -Message "Managing all active physical network adapters (you may briefly lose connectivity)." -Level "Information"
    # Try to get the active physical adapters
    Try {
        $Adapters = @(Get-NetAdapter -Physical -ErrorAction Stop | Where-Object { $_.Status -eq "Up" })
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to list the network adapters: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Network adapters" -Status "Failed")
    }
    # Determine if there are no active physical adapters
    If ($Adapters.Count -eq 0) {
        # No active physical adapters; log it
        Write-OZOLog -Message "Found no active physical network adapters." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "Network adapters" -Status "Succeeded")
    }
    # Set the status until an adapter needs a warning or fails, and count the adapters reset
    [String] $Status = "Succeeded"
    [Int32] $Reset = 0
    # Iterate over the adapters
    ForEach ($Adapter in $Adapters) {
        # Determine if the operator declined this adapter, or this is -WhatIf
        If ($PSCmdlet.ShouldProcess($Adapter.Name, "Renew the DHCP lease, disable and re-enable the network adapter") -eq $false) {
            # Operator declined, or this is -WhatIf; go on to the next adapter
            Continue
        }
        # Count the adapter as reset
        $Reset++
        # Try to renew the DHCP lease; the configuration's InterfaceIndex is the adapter's ifIndex (its Index is a different number)
        Try {
            $Configuration = Get-CimInstance -ClassName Win32_NetworkAdapterConfiguration -Filter ("InterfaceIndex = " + [Int32]$Adapter.ifIndex) -ErrorAction Stop | Select-Object -First 1
            # Determine if the adapter is configured by DHCP
            If ($null -ne $Configuration -and $Configuration.DHCPEnabled -eq $true) {
                # Configured by DHCP; renew the address
                Write-OZOLog -Message ("Interface " + $Adapter.Name + " is configured by DHCP. Attempting to renew the IP address.") -Level "Information"
                $Renewal = Invoke-CimMethod -InputObject $Configuration -MethodName "RenewDHCPLease" -Confirm:$false -ErrorAction Stop
                [Object] $ReturnValue = Get-OZOPropertyValue -InputObject $Renewal -Name "ReturnValue"
                # Determine if the renewal failed
                If ($null -ne $ReturnValue -and [Int64]$ReturnValue -ne 0) {
                    # Renewal failed; warn, since re-enabling the adapter also starts DHCP again
                    Write-OZOLog -Message ("Unable to renew the IP address of " + $Adapter.Name + " (return value " + $ReturnValue + ").") -Level "Warning"
                }
            }
        } Catch {
            # Failure; warn, since re-enabling the adapter also starts DHCP again
            Write-OZOLog -Message ("Unable to renew the IP address of " + $Adapter.Name + ": " + $_.Exception.Message) -Level "Warning"
        }
        # Try to disable the adapter; the operator already confirmed, so the cmdlet doesn't ask again
        Try {
            Disable-NetAdapter -Name $Adapter.Name -Confirm:$false -ErrorAction Stop
            # Success
        } Catch {
            # Failure; warn and go on to the next adapter
            Write-OZOLog -Message ("Failed to disable " + $Adapter.Name + ". Error message is: " + $_.Exception.Message) -Level "Warning"
            $Status = "Failed"
            Continue
        }
        # Log the disable
        Write-OZOLog -Message ("Disabled " + $Adapter.Name + "; attempting to re-enable.") -Level "Information"
        # Set the re-enable result and error until an attempt succeeds
        [Boolean] $Enabled = $false
        [String] $EnableError = ""
        # Iterate over two attempts to re-enable the adapter
        ForEach ($Attempt in @(1, 2)) {
            # Try to enable the adapter
            Try {
                Enable-NetAdapter -Name $Adapter.Name -Confirm:$false -ErrorAction Stop
                # Success; mark the adapter as enabled
                $Enabled = $true
                # Break
                Break
            } Catch {
                # Failure; keep the message
                $EnableError = $_.Exception.Message
                # Determine if this was the first attempt
                If ($Attempt -eq 1) {
                    # First attempt; warn, wait and try again
                    Write-OZOLog -Message ("Failed to re-enable " + $Adapter.Name + ": " + $EnableError + " Trying again.") -Level "Warning"
                    Start-Sleep -Seconds $IntervalSeconds
                }
            }
        }
        # Determine if the adapter is still disabled
        If ($Enabled -eq $false) {
            # Adapter is still disabled; log an error that says how to recover
            Write-OZOLog -Message ("Failed to re-enable " + $Adapter.Name + ": " + $EnableError + " The adapter is still disabled; enable it in Network Connections, or with Enable-NetAdapter -Name '" + $Adapter.Name + "'.") -Level "Error"
            $Status = "Failed"
            Continue
        }
        # Log the re-enable
        Write-OZOLog -Message ("Re-enabled " + $Adapter.Name + ".") -Level "Information"
        # Determine if the adapter didn't come back up in time
        If ((Wait-OZONetworkAdapter -Name $Adapter.Name -TimeoutSeconds $TimeoutSeconds -IntervalSeconds $IntervalSeconds) -eq $false) {
            # Adapter isn't up; warn, without overriding a failure
            Write-OZOLog -Message ($Adapter.Name + " didn't report a connection within " + $TimeoutSeconds + " seconds of being re-enabled.") -Level "Warning"
            # Determine if nothing has failed yet
            If ($Status -eq "Succeeded") {
                # Nothing failed; set the status to Warning
                $Status = "Warning"
            }
        }
    }
    # Determine if every adapter was declined, or this is -WhatIf
    If ($Reset -eq 0) {
        # Every adapter was declined; skip
        return (New-OZOTaskResult -Task "Network adapters" -Status "Skipped")
    }
    # Return
    return (New-OZOTaskResult -Task "Network adapters" -Status $Status)
}

# Update-OZOGroupPolicy function
Function Update-OZOGroupPolicy {
    <#
        .SYNOPSIS
        Refreshes Group Policy with gpupdate /force on a domain-joined computer, and fails when gpupdate exits with a code other than 0.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param ()
    # Try to find out whether the computer is part of a domain
    Try {
        [Boolean] $PartOfDomain = [Boolean](Get-CimInstance -ClassName Win32_ComputerSystem -ErrorAction Stop).PartOfDomain
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to determine whether the computer is part of a domain: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Group Policy" -Status "Failed")
    }
    # Determine if the computer isn't part of a domain
    If ($PartOfDomain -eq $false) {
        # Computer isn't part of a domain; log it and skip the task
        Write-OZOLog -Message "Computer is not part of a domain; skipping group policy update." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "Group Policy" -Status "Skipped")
    }
    # Computer is part of a domain; log it
    Write-OZOLog -Message "Computer is part of a domain. Refreshing computer policy." -Level "Information"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess("Group Policy", "Refresh (gpupdate /force)") -eq $false) {
        # Operator declined, or this is -WhatIf; skip the task
        return (New-OZOTaskResult -Task "Group Policy" -Status "Skipped")
    }
    # Try to refresh group policy
    Try {
        [Int32] $ExitCode = Invoke-OZOProcess -FilePath (Join-Path -Path (Get-OZOSystemPath) -ChildPath "gpupdate.exe") -Arguments "/force"
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to refresh computer policy: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Group Policy" -Status "Failed")
    }
    # Determine if gpupdate reported a problem
    If ($ExitCode -ne 0) {
        # gpupdate reported a problem; warn
        Write-OZOLog -Message ("Unable to refresh computer policy: gpupdate.exe finished with exit code " + $ExitCode + ".") -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Group Policy" -Status "Failed")
    }
    # gpupdate succeeded; log it
    Write-OZOLog -Message "Refreshed computer policy." -Level "Information"
    # Return
    return (New-OZOTaskResult -Task "Group Policy" -Status "Succeeded")
}

# Test-OZOUpdateCatalog function
Function Test-OZOUpdateCatalog {
    <#
        .SYNOPSIS
        Returns true when the Windows Update catalog answers on TCP port 80.
        .PARAMETER ComputerName
        Specifies the catalog's host name. The default is catalog.update.microsoft.com.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param (
        [Parameter(Mandatory = $false)][ValidateNotNullOrEmpty()][String] $ComputerName = "catalog.update.microsoft.com"
    )
    # The check only reads, so it runs under -WhatIf too; without this, Test-NetConnection prints a "What if" line
    $WhatIfPreference = $false
    # Try to connect; Test-NetConnection returns a result object even when the connection fails, so read TcpTestSucceeded
    Try {
        $Result = Test-NetConnection -ComputerName $ComputerName -CommonTCPPort HTTP -WarningAction SilentlyContinue -ErrorAction Stop
        # Success; return whether the connection succeeded
        return ((Get-OZOPropertyValue -InputObject $Result -Name "TcpTestSucceeded") -eq $true)
    } Catch {
        # Failure; the catalog can't be reached
        Write-Verbose -Message ("Unable to test the connection to " + $ComputerName + ": " + $_.Exception.Message)
        return $false
    }
}

# Test-OZOModuleSignature function
Function Test-OZOModuleSignature {
    <#
        .SYNOPSIS
        Checks the signature of every code file in a module folder, and returns one object per code file, link or missing required file.
        .DESCRIPTION
        A code file (.ps1, .psm1, .psd1, .ps1xml, .cdxml, .cat, .dll, .exe) passes only when its Authenticode signature is Valid, carries a timestamp and was made by a certificate whose thumbprint is in Thumbprint. A link or junction fails, and so does a required file that is missing. Other files (help and settings XML) aren't code that PowerShell loads, so they aren't checked.
        .PARAMETER Path
        Specifies the module's version folder.
        .PARAMETER Thumbprint
        Specifies the SHA1 thumbprints of the signing certificates to accept.
        .PARAMETER RequiredFile
        Specifies the names of the code files that must be in the folder.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Path,
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String[]] $Thumbprint,
        [Parameter(Mandatory = $false)][AllowEmptyCollection()][String[]] $RequiredFile = @()
    )
    # Set the extensions of code files, which must be signed
    $CodeExtensions = @(".ps1", ".psm1", ".psd1", ".ps1xml", ".cdxml", ".cat", ".dll", ".exe")
    # Get everything in the folder, hidden items included
    $Items = @(Get-ChildItem -LiteralPath $Path -Recurse -Force -ErrorAction Stop)
    # Iterate over the items
    ForEach ($Item in $Items) {
        # Determine if the item is a link or junction
        If ($Item.Attributes -band [System.IO.FileAttributes]::ReparsePoint) {
            # Item is a link or junction; it fails
            [PSCustomObject]@{ Result = "Fail"; Path = $Item.FullName; Detail = "Link or junction" }
            Continue
        }
        # Determine if the item is a folder or not a code file
        If ($Item.PSIsContainer -or $CodeExtensions -notcontains $Item.Extension.ToLowerInvariant()) {
            # Folder or data file; nothing to check
            Continue
        }
        # Get the file's signature and signer
        $Signature = Get-AuthenticodeSignature -LiteralPath $Item.FullName
        $Signer = Get-OZOPropertyValue -InputObject $Signature -Name "SignerCertificate"
        [String] $SignerThumbprint = "none"
        # Determine if there is a signer
        If ($null -ne $Signer) {
            # Signer exists; get its thumbprint
            $SignerThumbprint = [String](Get-OZOPropertyValue -InputObject $Signer -Name "Thumbprint")
        }
        [Boolean] $Timestamped = ($null -ne (Get-OZOPropertyValue -InputObject $Signature -Name "TimeStamperCertificate"))
        # Determine if the file is validly signed, timestamped and by an allowed certificate
        If ([String](Get-OZOPropertyValue -InputObject $Signature -Name "Status") -eq "Valid" -and $Thumbprint -contains $SignerThumbprint -and $Timestamped -eq $true) {
            # File passes
            [PSCustomObject]@{ Result = "Pass"; Path = $Item.FullName; Detail = ("Signed by " + $SignerThumbprint) }
        } Else {
            # File fails; describe its signature
            [PSCustomObject]@{ Result = "Fail"; Path = $Item.FullName; Detail = ("Status " + [String](Get-OZOPropertyValue -InputObject $Signature -Name "Status") + "; signer " + $SignerThumbprint + "; timestamped " + $Timestamped) }
        }
    }
    # Iterate over the required files
    ForEach ($Name in $RequiredFile) {
        # Determine if the required file is missing
        If ((Test-Path -LiteralPath (Join-Path -Path $Path -ChildPath $Name) -PathType Leaf) -eq $false) {
            # File is missing; it fails
            [PSCustomObject]@{ Result = "Fail"; Path = (Join-Path -Path $Path -ChildPath $Name); Detail = "Missing" }
        }
    }
}

# Get-OZOAllUsersModulePath function
Function Get-OZOAllUsersModulePath {
    <#
        .SYNOPSIS
        Returns the all-users module folder of Windows PowerShell, <Program Files>\WindowsPowerShell\Modules, from Windows rather than from the process environment, which unelevated code can change. Only administrators can change this folder.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param ()
    # Return the all-users module folder
    return (Join-Path -Path ([Environment]::GetFolderPath([Environment+SpecialFolder]::ProgramFiles)) -ChildPath "WindowsPowerShell\Modules")
}

# Get-OZOReparsePoint function
Function Get-OZOReparsePoint {
    <#
        .SYNOPSIS
        Returns the folder and each of its parents that is a link or junction (a reparse point), and throws when one of them can't be read.
        .PARAMETER Path
        Specifies the folder.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([String])]
    Param (
        [Parameter(Mandatory = $true)][ValidateNotNullOrEmpty()][String] $Path
    )
    # Start with the folder itself; the parents come from the path's text, so a link along the way isn't followed
    $Folder = New-Object -TypeName System.IO.DirectoryInfo -ArgumentList ([System.IO.Path]::GetFullPath($Path))
    # Loop until past the root
    While ($null -ne $Folder) {
        # Determine if the folder is a link or junction; GetAttributes reads the link itself, and throws for a folder that doesn't exist
        If (([System.IO.File]::GetAttributes($Folder.FullName) -band [System.IO.FileAttributes]::ReparsePoint) -eq [System.IO.FileAttributes]::ReparsePoint) {
            # Folder is a link or junction; return it
            $Folder.FullName.TrimEnd("\")
        }
        # Go up one folder
        $Folder = $Folder.Parent
    }
}

# Import-OZOPSWindowsUpdate function
Function Import-OZOPSWindowsUpdate {
    <#
        .SYNOPSIS
        Imports the pinned version of PSWindowsUpdate after checking its files' signatures, and returns whether it worked and why not.
        .DESCRIPTION
        PSWindowsUpdate is third-party code that runs as administrator, so only version 2.2.1.5 is used, only from the all-users module folder (<Program Files>\WindowsPowerShell\Modules, which only administrators can change), only when that version folder and its parents aren't links or junctions, and only with every code file signed by its publisher's certificate. A copy elsewhere, such as in the user's Documents, isn't used. Returns an object with Imported (true or false) and Reason.
        .PARAMETER Version
        Specifies the version to use. The default is 2.2.1.5.
        .PARAMETER Thumbprint
        Specifies the SHA1 thumbprints of the publisher's signing certificates.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)][ValidateNotNullOrEmpty()][String] $Version = "2.2.1.5",
        [Parameter(Mandatory = $false)][ValidateNotNullOrEmpty()][String[]] $Thumbprint = @("44F9A4D2BB68267E25C23A70F7DE78C112785BC3")
    )
    # Set the install command to suggest
    [String] $InstallCommand = "Install-Module -Name PSWindowsUpdate -RequiredVersion " + $Version + " -Repository PSGallery -Scope AllUsers"
    # Set the all-users module folder, and the only version folder that is used; only administrators can change it, so the files can't be swapped between the check and the import
    [String] $AllUsersPath = Get-OZOAllUsersModulePath
    [String] $Base = [System.IO.Path]::GetFullPath((Join-Path -Path $AllUsersPath -ChildPath ("PSWindowsUpdate\" + $Version))).TrimEnd("\")
    # Try to find the pinned version, and the copy in the all-users folder
    Try {
        $Modules = @(Get-Module -ListAvailable -Name "PSWindowsUpdate" -ErrorAction Stop | Where-Object { $_.Version -eq [Version]$Version })
        $Module = @($Modules | Where-Object { [System.IO.Path]::GetFullPath([String]$_.ModuleBase).TrimEnd("\") -eq $Base }) | Select-Object -First 1
        # Success
    } Catch {
        # Failure; return the reason
        return [PSCustomObject]@{ Imported = $false; Reason = ("Unable to look for the PSWindowsUpdate module: " + $_.Exception.Message) }
    }
    # Determine if the pinned version isn't installed
    If ($Modules.Count -eq 0) {
        # Not installed; return the reason and the command that fixes it
        return [PSCustomObject]@{ Imported = $false; Reason = ("PSWindowsUpdate " + $Version + " isn't installed. Install it in an Administrator PowerShell: " + $InstallCommand) }
    }
    # Determine if the pinned version is installed only outside the all-users folder
    If ($null -eq $Module) {
        # Installed elsewhere only, such as in the user's Documents, which unelevated code can change; return the reason, naming each copy, and the command that fixes it
        return [PSCustomObject]@{ Imported = $false; Reason = ("PSWindowsUpdate " + $Version + " isn't installed in " + $AllUsersPath + ", where only administrators can change it, so the copy in " + (($Modules | ForEach-Object { [String]$_.ModuleBase }) -join "; ") + " wasn't loaded. Install it in an Administrator PowerShell: " + $InstallCommand) }
    }
    # Try to find links or junctions in the version folder's path
    Try {
        $Links = @(Get-OZOReparsePoint -Path $Base)
        # Success
    } Catch {
        # Failure; return the reason
        return [PSCustomObject]@{ Imported = $false; Reason = ("Unable to check the folders of PSWindowsUpdate " + $Version + " in " + $Base + ": " + $_.Exception.Message) }
    }
    # Determine if the version folder or a parent is a link or junction
    If ($Links.Count -gt 0) {
        # A folder is a link or junction, which could point the checked path somewhere unelevated code can change; return the reason, naming each one
        return [PSCustomObject]@{ Imported = $false; Reason = ("PSWindowsUpdate " + $Version + " in " + $Base + " isn't loaded, because these folders are links or junctions: " + ($Links -join "; ") + ". Reinstall it: " + $InstallCommand) }
    }
    # Try to check the signatures of the module's files
    Try {
        $Failures = @(Test-OZOModuleSignature -Path $Base -Thumbprint $Thumbprint -RequiredFile @("PSWindowsUpdate.dll", "PSWindowsUpdate.psd1", "PSWindowsUpdate.psm1", "PSWindowsUpdate.Format.ps1xml") | Where-Object { $_.Result -ne "Pass" })
        # Success
    } Catch {
        # Failure; return the reason
        return [PSCustomObject]@{ Imported = $false; Reason = ("Unable to check the signatures of PSWindowsUpdate " + $Version + " in " + $Base + ": " + $_.Exception.Message) }
    }
    # Determine if a file failed the check
    If ($Failures.Count -gt 0) {
        # A file failed; return the reason, naming each file
        return [PSCustomObject]@{ Imported = $false; Reason = ("PSWindowsUpdate " + $Version + " in " + $Base + " failed the signature check, so it wasn't loaded: " + (($Failures | ForEach-Object { (Split-Path -Path $_.Path -Leaf) + ": " + $_.Detail }) -join "; ") + ". Reinstall it: " + $InstallCommand) }
    }
    # Importing changes nothing that -WhatIf protects, and the module's own Unblock-File and New-Alias calls would print "What if" lines
    $WhatIfPreference = $false
    # Try to import the checked copy, by its path
    Try {
        Import-Module -Name (Join-Path -Path $Base -ChildPath "PSWindowsUpdate.psd1") -ErrorAction Stop
        # Success
    } Catch {
        # Failure; return the reason
        return [PSCustomObject]@{ Imported = $false; Reason = ("Unable to import PSWindowsUpdate " + $Version + ": " + $_.Exception.Message) }
    }
    # Return success
    return [PSCustomObject]@{ Imported = $true; Reason = "" }
}

# Install-OZOWindowsUpdate function
Function Install-OZOWindowsUpdate {
    <#
        .SYNOPSIS
        Installs every pending Windows update with PSWindowsUpdate, without restarting.
        .DESCRIPTION
        Fails when the Windows Update catalog can't be reached, when PSWindowsUpdate 2.2.1.5 is missing or fails its signature check, when the search or the install throws, or when an update's result is Failed or Aborted. Reports a needed restart in the result. Under -WhatIf, still searches for updates, but installs nothing.
        .PARAMETER CatalogHost
        Specifies the host name of the Windows Update catalog. The default is catalog.update.microsoft.com.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([PSCustomObject])]
    Param (
        [Parameter(Mandatory = $false)][ValidateNotNullOrEmpty()][String] $CatalogHost = "catalog.update.microsoft.com"
    )
    # Determine if the Windows Update catalog can't be reached
    If ((Test-OZOUpdateCatalog -ComputerName $CatalogHost) -eq $false) {
        # Catalog can't be reached; warn
        Write-OZOLog -Message "Unable to reach the Windows Update catalog." -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Windows updates" -Status "Failed")
    }
    # Get PSWindowsUpdate, checked
    $Import = Import-OZOPSWindowsUpdate
    # Determine if PSWindowsUpdate can't be used
    If ($Import.Imported -eq $false) {
        # PSWindowsUpdate can't be used; warn with the reason
        Write-OZOLog -Message ("Unable to check for Windows updates: " + $Import.Reason) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Windows updates" -Status "Failed")
    }
    # Try to search for pending updates; the search only reads, so it runs under -WhatIf too
    Try {
        # Search with WhatIf off; Get-WindowsUpdate writes all the updates as one collection, so unroll it into one object per update
        $Available = @(& { $WhatIfPreference = $false; Get-WindowsUpdate -ErrorAction Stop } | ForEach-Object { $_ })
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to query for Windows updates: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Windows updates" -Status "Failed")
    }
    # Determine if there are no pending updates
    If ($Available.Count -eq 0) {
        # No pending updates; log it
        Write-OZOLog -Message "Found no pending Windows updates." -Level "Information"
        # Return
        return (New-OZOTaskResult -Task "Windows updates" -Status "Succeeded")
    }
    # Log the pending updates
    Write-OZOLog -Message ("Found " + $Available.Count + " pending Windows updates: " + (($Available | ForEach-Object { ([String](Get-OZOPropertyValue -InputObject $_ -Name "KB") + " " + [String](Get-OZOPropertyValue -InputObject $_ -Name "Title")).Trim() }) -join "; ") + ".") -Level "Information"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess(($Available.Count.ToString() + " Windows updates"), "Install (Install-WindowsUpdate -AcceptAll -IgnoreReboot)") -eq $false) {
        # Operator declined, or this is -WhatIf; skip the task
        return (New-OZOTaskResult -Task "Windows updates" -Status "Skipped")
    }
    # Try to install the updates
    Try {
        # Install every update without restarting; unroll the results into one object each
        $Results = @(Install-WindowsUpdate -AcceptAll -IgnoreReboot -ErrorAction Stop | ForEach-Object { $_ })
        # Success
    } Catch {
        # Failure; warn
        Write-OZOLog -Message ("Unable to install Windows updates: " + $_.Exception.Message) -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Windows updates" -Status "Failed")
    }
    # Set the status until an update fails, and whether a restart is needed
    [String] $Status = "Succeeded"
    [Boolean] $Restart = $false
    # Keep the last result of each update; Install-WindowsUpdate writes each update once per stage (accept, download, install), and the last one holds the outcome
    $Latest = [System.Collections.Specialized.OrderedDictionary]::new()
    # Iterate over the results; a later stage replaces an earlier one
    ForEach ($Update in $Results) {
        # Keep this result as the update's latest, keyed by KB and title
        $Latest[([String](Get-OZOPropertyValue -InputObject $Update -Name "KB") + " " + [String](Get-OZOPropertyValue -InputObject $Update -Name "Title")).Trim()] = $Update
    }
    # Iterate over the updates' latest results
    ForEach ($Update in $Latest.Values) {
        # Get the update's result
        [String] $Result = Get-OZOPropertyValue -InputObject $Update -Name "Result"
        # Determine if the update needs a restart
        If ((Get-OZOPropertyValue -InputObject $Update -Name "RebootRequired") -eq $true) {
            # Update needs a restart; note it
            $Restart = $true
        }
        # Determine if the update failed
        If (@("Failed", "Aborted") -contains $Result) {
            # Update failed; warn
            Write-OZOLog -Message ("Unable to install Windows update " + ([String](Get-OZOPropertyValue -InputObject $Update -Name "KB") + " " + [String](Get-OZOPropertyValue -InputObject $Update -Name "Title")).Trim() + ": the result is " + $Result + ".") -Level "Warning"
            $Status = "Failed"
        }
    }
    # Start with no signals
    [String[]] $Signals = @()
    # Determine if an update needs a restart
    If ($Restart -eq $true) {
        # Restart needed; add the signal
        $Signals = @("Windows updates installed now")
    }
    # Determine if every update installed
    If ($Status -eq "Succeeded") {
        # Every update installed; log success
        Write-OZOLog -Message "Installed Windows updates." -Level "Information"
    }
    # Return
    return (New-OZOTaskResult -Task "Windows updates" -Status $Status -RestartNeeded $Restart -Signals $Signals)
}

# Test-OZOPendingReboot function
Function Test-OZOPendingReboot {
    <#
        .SYNOPSIS
        Checks whether a restart is pending, and logs what shows it.
        .DESCRIPTION
        Counts three signals: the Component Based Servicing RebootPending key, the Windows Update Agent's RebootRequired (or, when the agent can't be asked, the Windows Update RebootRequired key), and a pending computer rename. Pending file rename operations are logged for information only, because ordinary installers leave them behind.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([PSCustomObject])]
    Param ()
    # Start with no signals
    $Signals = [System.Collections.Generic.List[String]]::new()
    # Determine if Component Based Servicing indicates a pending reboot
    If ((Test-OZORegistryKey -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\Component Based Servicing\RebootPending") -eq $true) {
        # Component Based Servicing indicates a pending reboot; add the signal
        $Signals.Add("Component Based Servicing")
    }
    # Try to ask the Windows Update Agent whether a restart is needed
    Try {
        # Determine if the Windows Update Agent reports that a restart is needed
        If ((Get-OZOUpdateRebootRequired) -eq $true) {
            # Windows Update Agent reports a restart is needed; add the signal
            $Signals.Add("Windows Update")
        }
    } Catch {
        # Failure; fall back to the Windows Update registry key
        Write-Verbose -Message ("Unable to ask the Windows Update Agent whether a restart is needed: " + $_.Exception.Message)
        # Determine if the Windows Update key indicates a pending reboot
        If ((Test-OZORegistryKey -Path "HKLM:\SOFTWARE\Microsoft\Windows\CurrentVersion\WindowsUpdate\Auto Update\RebootRequired") -eq $true) {
            # Windows Update key indicates a pending reboot; add the signal
            $Signals.Add("Windows Update")
        }
    }
    # Get the active and the pending computer name
    [String] $ActiveName = Get-OZORegistryValue -Path "HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ActiveComputerName" -Name "ComputerName"
    [String] $PendingName = Get-OZORegistryValue -Path "HKLM:\SYSTEM\CurrentControlSet\Control\ComputerName\ComputerName" -Name "ComputerName"
    # Determine if a computer rename is pending
    If ([String]::IsNullOrEmpty($ActiveName) -eq $false -and [String]::IsNullOrEmpty($PendingName) -eq $false -and $ActiveName -ne $PendingName) {
        # Computer rename is pending; add the signal
        $Signals.Add("Computer rename")
    }
    # Determine if file operations are waiting for a restart; an empty value means none
    If (@(Get-OZORegistryValue -Path "HKLM:\SYSTEM\CurrentControlSet\Control\Session Manager" -Name "PendingFileRenameOperations" | Where-Object { [String]::IsNullOrEmpty($_) -eq $false }).Count -gt 0) {
        # File operations are waiting; log it, without counting it as a pending reboot
        Write-OZOLog -Message "Windows has file operations waiting for a restart (PendingFileRenameOperations). Ordinary installers leave these behind, so they aren't counted as a pending reboot." -Level "Information"
    }
    # Determine if a pending reboot was detected
    If ($Signals.Count -gt 0) {
        # Pending reboot was detected; warn, naming the signals
        Write-OZOLog -Message ("Detected a pending reboot: " + ($Signals -join ", ") + ".") -Level "Warning"
        # Return
        return (New-OZOTaskResult -Task "Pending reboot" -Status "Succeeded" -RestartNeeded $true -Signals $Signals.ToArray())
    }
    # Pending reboot wasn't detected; log it
    Write-OZOLog -Message "No pending reboot detected." -Level "Information"
    # Return
    return (New-OZOTaskResult -Task "Pending reboot" -Status "Succeeded")
}

# Restart-OZOComputer function
Function Restart-OZOComputer {
    <#
        .SYNOPSIS
        Restarts the computer, and returns false when the restart can't be started.
    #>
    # Parameters
    [CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'Medium')]
    [OutputType([Boolean])]
    Param ()
    # Log the restart
    Write-OZOLog -Message "Rebooting." -Level "Warning"
    # Determine if the operator declined, or this is -WhatIf
    If ($PSCmdlet.ShouldProcess($env:COMPUTERNAME, "Restart the computer") -eq $false) {
        # Operator declined, or this is -WhatIf; nothing failed
        return $true
    }
    # Try to restart the computer; the operator already confirmed, so the cmdlet doesn't ask again
    Try {
        Restart-Computer -Force -Confirm:$false -ErrorAction Stop
        # Success
    } Catch {
        # Failure; log an error
        Write-OZOLog -Message ("Unable to restart the computer: " + $_.Exception.Message) -Level "Error"
        # Return
        return $false
    }
    # Return
    return $true
}

# Test-OZOProcessScript function
Function Test-OZOProcessScript {
    <#
        .SYNOPSIS
        Returns true when this PowerShell process was started to run this script with -File, and not with -NoExit.
        .PARAMETER ScriptPath
        Specifies the full path of this script.
        .PARAMETER CommandLineArgument
        Specifies this process's command-line arguments. The default is [Environment]::GetCommandLineArgs().
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Boolean])]
    Param (
        [Parameter(Mandatory = $true)][AllowEmptyString()][String] $ScriptPath,
        [Parameter(Mandatory = $false)][AllowEmptyCollection()][String[]] $CommandLineArgument = [Environment]::GetCommandLineArgs()
    )
    # Determine if there is no script path
    If ([String]::IsNullOrEmpty($ScriptPath) -eq $true) {
        # No script path; return
        return $false
    }
    # Get the first script named on the command line, which is the script that this process was started to run, if any
    [String] $StartedScript = $CommandLineArgument | Where-Object { $_ -like "*.ps1" } | Select-Object -First 1
    # Return whether it is this script and the process wasn't started with -NoExit
    return ($StartedScript -match ('(^|[\\/])' + [Regex]::Escape((Split-Path -Path $ScriptPath -Leaf)) + '$') -and @($CommandLineArgument | Where-Object { $_ -match '^[-/]+noe' }).Count -eq 0)
}

# Invoke-OZOSupportDoctor function
Function Invoke-OZOSupportDoctor {
    <#
        .SYNOPSIS
        Runs the maintenance tasks in order, each in its own Try, then reboots when asked. Returns the exit code: 1 when the session isn't interactive, a task failed or the restart can't be started, 3010 when a restart is pending and Reboot is false, otherwise 0.
        .PARAMETER Reboot
        Specifies whether the operator asked for a reboot.
        .PARAMETER SkipNetworkAdapterReset
        Specifies whether the operator asked to leave the network adapters alone.
    #>
    # Parameters
    [CmdletBinding()]
    [OutputType([Int32])]
    Param (
        [Parameter(Mandatory = $true)][Boolean] $Reboot,
        [Parameter(Mandatory = $true)][Boolean] $SkipNetworkAdapterReset
    )
    # Log a process start message
    Write-OZOLog -Message "Starting OZO Windows Support Doctor." -Level "Information"
    # Determine if the session isn't user-interactive
    If ((Test-OZOInteractiveSession) -eq $false) {
        # Session isn't user-interactive; refuse, before any task and before any reboot
        Write-OZOLog -Message "Please run this script in an interactive session." -Level "Error"
        # Return
        return 1
    }
    # Set the tasks, in order: DISM repairs the component store that SFC repairs from, so it runs first
    $Tasks = @(
        @{ Name = "Disk free space"; Command = "Test-OZODiskFreeSpace"; Arguments = @{} },
        @{ Name = "DISM"; Command = "Repair-OZOWindowsImage"; Arguments = @{} },
        @{ Name = "SFC"; Command = "Invoke-OZOSystemFileCheck"; Arguments = @{} },
        @{ Name = "DNS cache"; Command = "Clear-OZODnsCache"; Arguments = @{} },
        @{ Name = "Network adapters"; Command = "Reset-OZONetworkAdapter"; Arguments = @{ Skip = $SkipNetworkAdapterReset } },
        @{ Name = "Group Policy"; Command = "Update-OZOGroupPolicy"; Arguments = @{} },
        @{ Name = "Windows updates"; Command = "Install-OZOWindowsUpdate"; Arguments = @{} },
        @{ Name = "Pending reboot"; Command = "Test-OZOPendingReboot"; Arguments = @{} }
    )
    # Start with no results
    $Results = [System.Collections.Generic.List[PSCustomObject]]::new()
    # Iterate over the tasks
    ForEach ($Task in $Tasks) {
        # Try to run the task; no task can stop the ones after it
        Try {
            $Arguments = $Task.Arguments
            $Result = @(& $Task.Command @Arguments) | Where-Object { $null -ne (Get-OZOPropertyValue -InputObject $_ -Name "Status") } | Select-Object -Last 1
            # Determine if the task returned no result
            If ($null -eq $Result) {
                # No result; count it as failed
                Write-OZOLog -Message ("The " + $Task.Name + " task returned no result.") -Level "Error"
                $Result = New-OZOTaskResult -Task $Task.Name -Status "Failed"
            }
        } Catch {
            # Failure; log the unexpected error and count the task as failed
            Write-OZOLog -Message ("Unexpected error in the " + $Task.Name + " task: " + $_.Exception.Message) -Level "Error"
            $Result = New-OZOTaskResult -Task $Task.Name -Status "Failed"
        }
        # Add the task's result
        $Results.Add($Result)
    }
    # Get the failed tasks, and whether a restart is pending
    $Failed = @($Results | Where-Object { $_.Status -eq "Failed" } | ForEach-Object { $_.Task })
    [Boolean] $Pending = @($Results | Where-Object { $_.RestartNeeded -eq $true }).Count -gt 0
    # Determine if any task failed
    If ($Failed.Count -gt 0) {
        # Tasks failed; log their names
        Write-OZOLog -Message ("These tasks failed: " + ($Failed -join ", ") + ".") -Level "Warning"
    }
    # Log a process end message
    Write-OZOLog -Message "Finished OZO Windows Support Doctor." -Level "Information"
    # Determine if the operator requested a reboot
    If ($Reboot -eq $true) {
        # Operator requested a reboot; restart the computer
        # Determine if the restart can't be started
        If ((Restart-OZOComputer) -eq $false) {
            # Restart can't be started; return 1
            return 1
        }
    # ElseIf determine if a restart is pending
    } ElseIf ($Pending -eq $true) {
        # Restart is pending and the operator didn't request a reboot; recommend one
        Write-OZOLog -Message "Operator did not provide the Reboot parameter. Recommend rebooting at the next opportunity." -Level "Information"
    }
    # Determine if any task failed
    If ($Failed.Count -gt 0) {
        # A task failed; return 1
        return 1
    }
    # Determine if a restart is pending and the operator didn't request a reboot
    If ($Pending -eq $true -and $Reboot -eq $false) {
        # Restart is pending; return 3010
        return 3010
    }
    # Return 0
    return 0
}

# MAIN
# Control variable; the exit code is 0 for success, 1 for failure and 3010 for restart needed, or the 64-bit run's exit code after a relaunch
[Int32] $ExitCode = 1
# Try to run the maintenance
Try {
    # Determine if this is 32-bit PowerShell on 64-bit Windows
    If ((Test-OZOWow64Process) -eq $true) {
        # Process is 32-bit on 64-bit Windows; run again in 64-bit Windows PowerShell and pass on its exit code
        $ExitCode = Invoke-OZO64BitRelaunch -ScriptPath $PSCommandPath -BoundParameters $PSBoundParameters
    } Else {
        # Process isn't 32-bit on 64-bit Windows; run the maintenance
        $ExitCode = Invoke-OZOSupportDoctor -Reboot $Reboot.IsPresent -SkipNetworkAdapterReset $SkipNetworkAdapterReset.IsPresent
    }
    # Success
} Catch {
    # Failure; log the unexpected error and set the exit code to 1
    Write-OZOLog -Message ("Unexpected error: " + $_.Exception.Message) -Level "Error"
    $ExitCode = 1
}
# Determine if this process was started to run this script
If ((Test-OZOProcessScript -ScriptPath $PSCommandPath) -eq $true) {
    # Process was started to run this script; set its exit code too, because a module loaded through #Requires can make PowerShell ignore the code given to exit
    $Host.SetShouldExit($ExitCode)
}
# Exit with the exit code
exit $ExitCode
