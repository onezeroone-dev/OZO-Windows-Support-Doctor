# Helpers for the ozo-windows-support-doctor unit tests. Dot-source this file in a BeforeAll block.
[Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test helpers that build fake state in memory and in TestDrive; they have no -WhatIf to honour.')]
Param ()
# Nothing here changes the machine: the whole-script tests run a copy of the script whose every machine-touching command is replaced by a stub.

# Paths
$script:OZORepoRoot     = [System.IO.Path]::GetFullPath((Join-Path -Path $PSScriptRoot -ChildPath "..\.."))
$script:OZOScriptName   = "ozo-windows-support-doctor.ps1"
$script:OZOScriptPath   = Join-Path -Path $script:OZORepoRoot -ChildPath $script:OZOScriptName
$script:OZOFixtureRoot  = Join-Path -Path $script:OZORepoRoot -ChildPath "Tests\Fixtures"
$script:OZOModuleFixture = Join-Path -Path $script:OZOFixtureRoot -ChildPath "Modules"
# The development copies of the OZO and OZOFiles modules, cloned beside this repo (never the Gallery's copies): the script requires OZO 1.10.0 and OZOFiles 1.3.0
$script:OZODevModuleRoot = @(
    [System.IO.Path]::GetFullPath((Join-Path -Path $script:OZORepoRoot -ChildPath "..\OZO-PowerShell-Module")),
    [System.IO.Path]::GetFullPath((Join-Path -Path $script:OZORepoRoot -ChildPath "..\OZOFiles-PowerShell-Module"))
)
$script:OZODevModuleManifest = @(
    (Join-Path -Path $script:OZODevModuleRoot[0] -ChildPath "OZO\OZO.psd1"),
    (Join-Path -Path $script:OZODevModuleRoot[1] -ChildPath "OZOFiles\OZOFiles.psd1")
)
ForEach ($Manifest in $script:OZODevModuleManifest) {
    If (-not (Test-Path -LiteralPath $Manifest -PathType Leaf)) { throw ("The tests need the development module " + $Manifest + "; clone OZO-PowerShell-Module and OZOFiles-PowerShell-Module beside this repo, on their development branches.") }
}
# The signing certificate of PSWindowsUpdate 2.2.1.5 (PaulBlart's security review, M1; DECISIONS D5)
$script:OZOPSWUThumbprint = "44F9A4D2BB68267E25C23A70F7DE78C112785BC3"

Function Get-OZOScriptAst {
    # Parses a script file and returns its AST; throws on parse errors
    Param ([Parameter(Mandatory = $true)][String] $Path)
    $Tokens = $null
    $Errors = $null
    $Ast = [System.Management.Automation.Language.Parser]::ParseFile($Path, [ref]$Tokens, [ref]$Errors)
    If (@($Errors).Count -gt 0) { throw ("Parse errors in " + $Path + ": " + ($Errors -join "; ")) }
    return $Ast
}

Function Get-OZOFunctionScriptBlock {
    # Returns a script block that defines the script's functions; dot-source it in the test's scope, so #Requires and the main block never run.
    # With -AsStub, each function keeps its attributes and parameters but its body throws, so only a mock can make it work.
    Param (
        [Parameter(Mandatory = $true)][String] $Path,
        [Parameter(Mandatory = $false)][String[]] $Name = @(),
        [Parameter(Mandatory = $false)][Switch] $AsStub
    )
    $Ast = Get-OZOScriptAst -Path $Path
    $Functions = @($Ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] })
    If ($Name.Count -gt 0) { $Functions = @($Functions | Where-Object { $Name -contains $_.Name }) }
    $Text = ForEach ($Function in $Functions) {
        If ($AsStub) {
            $ParamText = ""
            # A ParamBlockAst's extent doesn't include its attributes ([CmdletBinding()], [OutputType()]), so add them, or the stub loses its common parameters
            If ($null -ne $Function.Body.ParamBlock) { $ParamText = ((@($Function.Body.ParamBlock.Attributes | ForEach-Object { $_.Extent.Text }) + $Function.Body.ParamBlock.Extent.Text) -join "`r`n") }
            "Function " + $Function.Name + " {`r`n" + $ParamText + "`r`nthrow 'Test stub of " + $Function.Name + " called without a mock.'`r`n}"
        } Else {
            $Function.Extent.Text
        }
    }
    return [ScriptBlock]::Create(($Text -join "`r`n"))
}

Function Get-OZOTestDriveRoot {
    # Returns the file-system path of Pester's TestDrive, with a trailing backslash
    return ([System.IO.Path]::GetFullPath((Get-PSDrive -Name TestDrive).Root).TrimEnd("\") + "\")
}

Function New-OZOSandboxCopy {
    # Copies a version of the script into a TestDrive folder under its own name, without #Requires -RunAsAdministrator, so the tests run unelevated,
    # and inserts the stub text just before the main block: the line "# MAIN" in this version, "# Create a Main object" in version 1.0.0.
    Param (
        [Parameter(Mandatory = $true)][String] $Path,
        [Parameter(Mandatory = $true)][String] $Stub
    )
    $Lines = @(Get-Content -LiteralPath $Path)
    # This version: line 1 is exactly the elevation requirement, so drop it. Version 1.0.0: one combined #Requires line, so drop only its elevation token.
    If ($Lines[0] -ceq "#Requires -RunAsAdministrator") {
        $Body = @($Lines[1..($Lines.Count - 1)])
    } ElseIf ($Lines[0] -cmatch '^#Requires .*-RunAsAdministrator') {
        $Body = @(($Lines[0] -creplace '\s*-RunAsAdministrator', '')) + @($Lines[1..($Lines.Count - 1)])
    } Else {
        throw "Line 1 of the script doesn't require elevation as expected; the sandbox copy would drift."
    }
    $Index = [Array]::IndexOf($Body, "# MAIN")
    If ($Index -lt 0) { $Index = [Array]::IndexOf($Body, "# Create a Main object") }
    If ($Index -lt 0) { throw "No '# MAIN' or '# Create a Main object' line to insert the stubs before." }
    $Body = @($Body[0..($Index - 1)]) + @($Stub) + @($Body[$Index..($Body.Count - 1)])
    $Folder = Join-Path -Path (Get-OZOTestDriveRoot) -ChildPath ("sut-" + [Guid]::NewGuid().ToString("N"))
    $null = New-Item -ItemType Directory -Path $Folder
    $Copy = Join-Path -Path $Folder -ChildPath $script:OZOScriptName
    [System.IO.File]::WriteAllText($Copy, (($Body -join "`r`n") + "`r`n"), [System.Text.Encoding]::ASCII)
    return $Copy
}

Function Get-OZODefaultFake {
    # The fake machine of a clean run: one physical adapter up, a healthy image, nothing pending, PSWindowsUpdate checked, no updates
    return @{
        Interactive       = $true
        Wow64             = "0"
        RealRelaunch      = $false
        RelaunchExit      = 0
        Disks             = @(@{ DeviceID = "C:"; Size = [Int64]256GB; FreeSpace = [Int64]100GB })
        DiskThrows        = $false
        DismState         = "Healthy"
        DismRestart       = $false
        DismThrows        = ""
        SfcExit           = 0
        GpupdateExit      = 0
        ProcessThrows     = ""
        DnsThrows         = $false
        Adapters          = @(@{ Name = "Ethernet"; ifIndex = 20; Status = "Up"; Physical = $true })
        AdapterListThrows = $false
        Configs           = @(@{ Index = 99; InterfaceIndex = 20; DHCPEnabled = $true })
        RenewReturn       = 0
        DisableFails      = @()
        EnableFails       = @()
        WaitStatus        = @()
        WaitIndex         = 0
        PartOfDomain      = $true
        DomainThrows      = $false
        CatalogReachable  = $true
        PswuImported      = $true
        PswuReason        = ""
        Updates           = @()
        UpdateResults     = @()
        GetUpdateThrows   = ""
        InstallThrows     = $false
        RegistryKeys      = @()
        WuReboot          = "no"
        ActiveName        = "PC1"
        PendingName       = "PC1"
        Pfro              = @()
        RestartThrows     = $false
        ThrowIn           = ""
        SleepCount        = 0
    }
}

# The stubs for the whole-script tests, inserted just before the main block. They are script-scope functions, so they win over cmdlets and over
# the script's own functions defined above them. They read the fake machine from $env:OZO_FAKE (JSON) once, keep it in the AppDomain so that
# class methods (version 1.0.0) and functions reach the same object, and report every call on standard output as a "CALL" line.
# Fakes of commands that honour -WhatIf in Windows (Disable-NetAdapter, Enable-NetAdapter, Clear-DnsClientCache, Invoke-CimMethod, Restart-Computer)
# honour it too; the others (Start-Process and Repair-WindowsImage on 5.1, PSWindowsUpdate's cmdlets, unknown) don't, so the script must not rely on them.
# The PSWindowsUpdate fakes write what the real 2.2.1.5 writes (lab run, 2026-12-13). Get-WindowsUpdate writes one Collection[PSObject] holding every
# update it found, or nothing when there are none; the unary comma keeps the collection whole, since Write-Output -NoEnumerate is ignored in a 5.1
# script function. Install-WindowsUpdate writes each update object three times, once per stage: accept, download and install.
$script:OZOStub = @'
# --- TEST STUBS (Tests\Support\OZOTestSupport.ps1): every command that reads or changes the machine is replaced ---
If ([String]::IsNullOrEmpty($env:OZO_FAKE)) { [Console]::WriteLine("STUB GUARD: OZO_FAKE isn't set"); exit 99 }
[AppDomain]::CurrentDomain.SetData("OZOFake", ($env:OZO_FAKE | ConvertFrom-Json))
[Console]::WriteLine("STUBS LOADED")
# The helpers are global, so that the fakes injected into the OZO module's scope (below) reach them too
Function global:Get-OZOStubFake { [AppDomain]::CurrentDomain.GetData("OZOFake") }
Function global:Write-OZOStubCall { Param ([String] $Text) [Console]::WriteLine("CALL " + $Text) }
Function New-OZOLogger { $Logger = [PSCustomObject]@{ Kind = "FakeLogger" }; $Logger | Add-Member -MemberType ScriptMethod -Name Write -Value { Param ($Message, $Level) [Console]::WriteLine("LOG " + $Level + ": " + $Message) }; return $Logger }
Function Get-CimInstance {
    Param ($ClassName, $Filter, $Namespace, $ErrorAction)
    $F = Get-OZOStubFake
    Switch ($ClassName) {
        "Win32_LogicalDisk" { If ($F.DiskThrows) { throw "Fake disk CIM failure." }; ForEach ($D in @($F.Disks)) { [PSCustomObject]@{ DeviceID = $D.DeviceID; Size = $D.Size; FreeSpace = $D.FreeSpace } } }
        "Win32_ComputerSystem" { If ($F.DomainThrows) { throw "Fake computer CIM failure." }; [PSCustomObject]@{ PartOfDomain = [Boolean]$F.PartOfDomain } }
        "Win32_NetworkAdapterConfiguration" {
            $Configs = @($F.Configs)
            If ($Filter -match '^InterfaceIndex = (\d+)$') { $Wanted = [Int32]$Matches[1]; $Configs = @($Configs | Where-Object { $_.InterfaceIndex -eq $Wanted }) } ElseIf (-not [String]::IsNullOrEmpty($Filter)) { throw ("STUB: unexpected filter " + $Filter) }
            ForEach ($C in $Configs) { [PSCustomObject]@{ Index = $C.Index; InterfaceIndex = $C.InterfaceIndex; DHCPEnabled = [Boolean]$C.DHCPEnabled } }
        }
        Default { throw ("STUB: unexpected CIM class " + $ClassName) }
    }
}
Function Invoke-CimMethod { [CmdletBinding(SupportsShouldProcess = $true)] Param ($InputObject, $MethodName) If ($PSCmdlet.ShouldProcess([String]$InputObject.InterfaceIndex, $MethodName)) { Write-OZOStubCall ($MethodName + " InterfaceIndex=" + $InputObject.InterfaceIndex); [PSCustomObject]@{ ReturnValue = [UInt32](Get-OZOStubFake).RenewReturn } } }
Function Get-WmiObject {
    # Version 1.0.0 only. Returns configurations that match no adapter as $null-free PSCustomObjects; one that matches is cast to ManagementBaseObject there and fails, which a fake can't avoid
    Param ([Parameter(Position = 0)] $Class)
    $F = Get-OZOStubFake
    If ($Class -eq "Win32_ComputerSystem") { return [PSCustomObject]@{ PartOfDomain = [Boolean]$F.PartOfDomain } }
    ForEach ($C in @($F.Configs)) { $O = [PSCustomObject]@{ Index = $C.Index; InterfaceIndex = $C.InterfaceIndex; DHCPEnabled = [Boolean]$C.DHCPEnabled }; $O | Add-Member -MemberType ScriptMethod -Name RenewDHCPLease -Value { [Console]::WriteLine("CALL RenewDHCPLease InterfaceIndex=" + $this.InterfaceIndex) }; $O }
}
Function Start-Process {
    # Version 1.0.0 only. A real relaunch (W64 tests) goes through, without -WindowStyle Hidden, which would hide the console that the child shares with the test run
    Param ($FilePath, $ArgumentList, [Switch] $Wait, [Switch] $NoNewWindow, $ErrorAction)
    $Leaf = Split-Path -Path $FilePath -Leaf
    If ($Leaf -eq "powershell.exe" -and (Get-OZOStubFake).RealRelaunch) { Microsoft.PowerShell.Management\Start-Process -FilePath $FilePath -ArgumentList ([String]$ArgumentList -replace '-WindowStyle Hidden ', '') -Wait -NoNewWindow; return }
    Write-OZOStubCall ("Process " + $Leaf + " " + $ArgumentList)
}
Function global:Invoke-OZOStubProcess {
    Param ($FilePath, $Arguments)
    $F = Get-OZOStubFake
    $Leaf = Split-Path -Path $FilePath -Leaf
    If ($F.ProcessThrows -eq $Leaf) { throw [System.ComponentModel.Win32Exception]::new(2) }
    If ($Leaf -eq "powershell.exe") {
        If ($F.RealRelaunch) { $StartInfo = New-Object -TypeName System.Diagnostics.ProcessStartInfo -ArgumentList $FilePath, $Arguments; $StartInfo.UseShellExecute = $false; $Process = [System.Diagnostics.Process]::Start($StartInfo); $Process.WaitForExit(); $Code = $Process.ExitCode; $Process.Dispose(); return [Int32]$Code }
        Write-OZOStubCall ("Relaunch " + $FilePath + " " + $Arguments + " MARKER=" + [Environment]::GetEnvironmentVariable("OZO_WSD_RELAUNCHED", "Process"))
        return [Int32]$F.RelaunchExit
    }
    Write-OZOStubCall ("Process " + $Leaf + " " + $Arguments)
    If ($Leaf -eq "sfc.exe") { return [Int32]$F.SfcExit }
    If ($Leaf -eq "gpupdate.exe") { return [Int32]$F.GpupdateExit }
    throw ("STUB: unexpected program " + $FilePath)
}
Function Invoke-OZOProcess { Param ($FilePath, $Arguments) Invoke-OZOStubProcess -FilePath $FilePath -Arguments $Arguments }
Function Repair-WindowsImage {
    Param ([Switch] $Online, [Switch] $RestoreHealth, [Switch] $NoRestart, $ErrorAction)
    $F = Get-OZOStubFake
    Write-OZOStubCall ("Repair-WindowsImage NoRestart=" + [Boolean]$NoRestart)
    If (-not [String]::IsNullOrEmpty($F.DismThrows)) { throw $F.DismThrows }
    [PSCustomObject]@{ ImageHealthState = $F.DismState; RestartNeeded = [Boolean]$F.DismRestart }
}
Function Clear-DnsClientCache { [CmdletBinding(SupportsShouldProcess = $true)] Param () If ($PSCmdlet.ShouldProcess("DNS", "Clear")) { If ((Get-OZOStubFake).DnsThrows) { throw "Fake DNS failure." }; Write-OZOStubCall "Clear-DnsClientCache" } }
Function Get-NetAdapter {
    Param ([Parameter(Position = 0)] $Name, [Switch] $Physical)
    $F = Get-OZOStubFake
    $All = @($F.Adapters)
    If (-not [String]::IsNullOrEmpty($Name)) {
        $A = @($All | Where-Object { $_.Name -eq $Name }) | Select-Object -First 1
        If ($null -eq $A) { throw ("Fake: no adapter named " + $Name) }
        $Status = $A.Status
        $Queue = @($F.WaitStatus)
        If ($Queue.Count -gt $F.WaitIndex) { $Status = $Queue[$F.WaitIndex]; $F.WaitIndex = $F.WaitIndex + 1 }
        return [PSCustomObject]@{ Name = $A.Name; ifIndex = [Int32]$A.ifIndex; Status = $Status }
    }
    If ($F.AdapterListThrows) { throw "Fake: unable to list the adapters." }
    If ($Physical) { $All = @($All | Where-Object { $_.Physical }) }
    ForEach ($A in $All) { [PSCustomObject]@{ Name = $A.Name; ifIndex = [Int32]$A.ifIndex; Status = $A.Status } }
}
Function Disable-NetAdapter { [CmdletBinding(SupportsShouldProcess = $true)] Param ($Name) If ($PSCmdlet.ShouldProcess($Name, "Disable")) { If (@((Get-OZOStubFake).DisableFails) -contains $Name) { throw ("Fake: unable to disable " + $Name) }; Write-OZOStubCall ("Disable-NetAdapter " + $Name) } }
Function Enable-NetAdapter {
    [CmdletBinding(SupportsShouldProcess = $true)] Param ($Name)
    If ($PSCmdlet.ShouldProcess($Name, "Enable")) {
        $F = Get-OZOStubFake
        Write-OZOStubCall ("Enable-NetAdapter " + $Name)
        $Fails = [System.Collections.ArrayList]@($F.EnableFails)
        If ($Fails.Contains($Name)) { $Fails.Remove($Name); $F.EnableFails = @($Fails); throw ("Fake: unable to enable " + $Name) }
    }
}
Function Test-NetConnection { Param ($ComputerName, $CommonTCPPort, $Port, $WarningAction, $ErrorAction, $InformationLevel) Write-OZOStubCall ("Test-NetConnection " + $ComputerName); [PSCustomObject]@{ ComputerName = $ComputerName; TcpTestSucceeded = [Boolean](Get-OZOStubFake).CatalogReachable } }
Function Import-OZOPSWindowsUpdate { $F = Get-OZOStubFake; Write-OZOStubCall "Import-OZOPSWindowsUpdate"; [PSCustomObject]@{ Imported = [Boolean]$F.PswuImported; Reason = [String]$F.PswuReason } }
Function Get-WindowsUpdate { Param ($ErrorAction) $F = Get-OZOStubFake; Write-OZOStubCall ("Get-WindowsUpdate WhatIf=" + [Boolean]$WhatIfPreference); If (-not [String]::IsNullOrEmpty($F.GetUpdateThrows)) { throw $F.GetUpdateThrows }; $Found = New-Object -TypeName "System.Collections.ObjectModel.Collection[PSObject]"; ForEach ($U in @($F.Updates)) { $Found.Add([PSCustomObject]@{ KB = $U.KB; Title = $U.Title }) }; If ($Found.Count -gt 0) { , $Found } }
Function Install-WindowsUpdate { Param ([Switch] $AcceptAll, [Switch] $IgnoreReboot, $ErrorAction) $F = Get-OZOStubFake; Write-OZOStubCall ("Install-WindowsUpdate AcceptAll=" + [Boolean]$AcceptAll + " IgnoreReboot=" + [Boolean]$IgnoreReboot); If ($F.InstallThrows) { throw "Fake install failure." }; ForEach ($U in @($F.UpdateResults)) { $Update = [PSCustomObject]@{ KB = $U.KB; Title = $U.Title; Result = $U.Result; RebootRequired = [Boolean]$U.RebootRequired }; $Update; $Update; $Update } }
Function Test-Path {
    [CmdletBinding()] Param ([Parameter(Position = 0)] $Path, $LiteralPath, $PathType)
    $Target = [String]$LiteralPath
    If ([String]::IsNullOrEmpty($Target)) { $Target = [String]$Path }
    If ($Target -like "HKLM:*") { return (@((Get-OZOStubFake).RegistryKeys) -contains $Target) }
    Microsoft.PowerShell.Management\Test-Path @PSBoundParameters
}
Function Get-ItemProperty { Param ($Path, $Name, $ErrorAction) $F = Get-OZOStubFake; If (@($F.Pfro).Count -gt 0) { return [PSCustomObject]@{ PendingFileRenameOperations = @($F.Pfro) } }; throw "Fake: the property doesn't exist." }
Function global:Get-OZOStubRegistryValue {
    Param ($Path, $Name)
    $F = Get-OZOStubFake
    If ($Name -eq "PendingFileRenameOperations") { return @($F.Pfro) }
    If ($Path -like "*\ActiveComputerName") { return $F.ActiveName }
    If ($Path -like "*\ComputerName\ComputerName") { return $F.PendingName }
    throw ("STUB: unexpected registry value " + $Path + " " + $Name)
}
Function global:Get-OZOStubUpdateReboot { $F = Get-OZOStubFake; If ($F.WuReboot -eq "throw") { throw "Fake: the Windows Update Agent can't be reached." }; return ($F.WuReboot -eq "yes") }
# Version 1.1.0 and earlier: the script's own copies of these seams
Function Get-OZORegistryValue { Param ($Path, $Name) Get-OZOStubRegistryValue -Path $Path -Name $Name }
Function Get-OZOUpdateRebootRequired { Get-OZOStubUpdateReboot }
# Version 1.1.1 and later: the OZO module's own functions call these seams inside the module, where a script-scope stub can't reach, so replace them in the module's scope.
# Fail closed if one has been renamed, rather than let a test read the real registry or start a real process. Version 1.0.0 doesn't load OZO.
$OZOStubModule = Get-Module -Name OZO
If ($null -ne $OZOStubModule) {
    $OZOStubMissing = @(. $OZOStubModule { @("Invoke-OZOProcess", "Test-OZORegistryKeyPresent", "Get-OZORegistryValueData", "Get-OZOUpdateAgentRebootRequired") | Where-Object { $null -eq (Get-Item -LiteralPath ("Function:\" + $_) -ErrorAction SilentlyContinue) } })
    If ($OZOStubMissing.Count -gt 0) { [Console]::WriteLine("STUB GUARD: the OZO module has no " + ($OZOStubMissing -join ", ")); exit 98 }
    . $OZOStubModule {
        Function script:Invoke-OZOProcess { Param ($FilePath, $Arguments) Invoke-OZOStubProcess -FilePath $FilePath -Arguments $Arguments }
        Function script:Test-OZORegistryKeyPresent { Param ($Path) return (@((Get-OZOStubFake).RegistryKeys) -contains $Path) }
        Function script:Get-OZORegistryValueData { Param ($Path, $Name) Get-OZOStubRegistryValue -Path $Path -Name $Name }
        Function script:Get-OZOUpdateAgentRebootRequired { Get-OZOStubUpdateReboot }
    }
    ForEach ($OZOStubLoaded in @(Get-Module -Name OZO, OZOFiles)) { [Console]::WriteLine("STUB MODULE " + $OZOStubLoaded.Name + " " + $OZOStubLoaded.Version + " " + $OZOStubLoaded.ModuleBase) }
}
Function Test-OZOInteractiveSession { [Boolean](Get-OZOStubFake).Interactive }
If ((Get-OZOStubFake).Wow64 -ne "real") { Function Test-OZOWow64Process { ((Get-OZOStubFake).Wow64 -eq "1") } }
Function Restart-Computer { [CmdletBinding(SupportsShouldProcess = $true)] Param ([Switch] $Force) If ($PSCmdlet.ShouldProcess("computer", "Restart")) { If ((Get-OZOStubFake).RestartThrows) { throw "Fake: restart refused." }; Write-OZOStubCall "Restart-Computer" } }
Function Start-Sleep { Param ($Seconds, $Milliseconds) $F = Get-OZOStubFake; $F.SleepCount = $F.SleepCount + 1; If ($F.SleepCount -gt 200) { throw "STUB: runaway Start-Sleep loop" }; Write-OZOStubCall ("Start-Sleep " + $Seconds) }
If (-not [String]::IsNullOrEmpty((Get-OZOStubFake).ThrowIn)) { Set-Item -LiteralPath ("Function:\" + (Get-OZOStubFake).ThrowIn) -Value { throw "Fake unexpected failure." } }
# --- END TEST STUBS ---
'@

Function Invoke-OZOChild {
    # Runs a stubbed sandbox copy with "powershell.exe -File" against a fake machine; returns an object with Out (text, one line per output line), Lines and Code.
    # PSModulePath points at the fixture modules (OZOLogger and PSWindowsUpdate stand-ins, which load quietly), the development OZO and OZOFiles modules, and Windows PowerShell's own modules only.
    Param (
        [Parameter(Mandatory = $true)][String] $Copy,
        [String[]] $Argument = @(),
        [Hashtable] $Machine = @{},
        [String] $PowerShell = (Join-Path -Path ([Environment]::SystemDirectory) -ChildPath "WindowsPowerShell\v1.0\powershell.exe"),
        [String] $SessionName = "Console",
        [Hashtable] $Environment = @{}
    )
    $Fake = Get-OZODefaultFake
    ForEach ($Key in $Machine.Keys) { $Fake[$Key] = $Machine[$Key] }
    $Variables = @{
        OZO_FAKE           = ($Fake | ConvertTo-Json -Depth 6 -Compress)
        PSModulePath       = ((@($script:OZOModuleFixture) + $script:OZODevModuleRoot + @(Join-Path -Path ([Environment]::SystemDirectory) -ChildPath "WindowsPowerShell\v1.0\Modules")) -join ";")
        SESSIONNAME        = $SessionName
        OZO_WSD_RELAUNCHED = $null
    }
    ForEach ($Key in $Environment.Keys) { $Variables[$Key] = $Environment[$Key] }
    $Saved = @{}
    ForEach ($Key in $Variables.Keys) { $Saved[$Key] = [Environment]::GetEnvironmentVariable($Key, "Process") }
    $global:LASTEXITCODE = -999
    Try {
        ForEach ($Key in $Variables.Keys) { [Environment]::SetEnvironmentVariable($Key, $Variables[$Key], "Process") }
        # Standard error is merged so that a failure is visible in Out; a 5.1 child's stderr can become an ErrorRecord, so keep the preference at Continue (powershell-pitfalls.md)
        $ErrorActionPreference = "Continue"
        $Lines = @(& $PowerShell -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $Copy @Argument 2>&1 | ForEach-Object { [String]$_ })
        $Code = $LASTEXITCODE
    } Finally {
        ForEach ($Key in $Saved.Keys) { [Environment]::SetEnvironmentVariable($Key, $Saved[$Key], "Process") }
    }
    return [PSCustomObject]@{ Out = ($Lines -join "`n"); Lines = $Lines; Code = $Code }
}

Function Get-OZOCallLine {
    # The CALL lines of a child run, without the CALL prefix
    Param ([Parameter(Mandatory = $true)][PSCustomObject] $Run)
    return @($Run.Lines | Where-Object { $_ -like "CALL *" } | ForEach-Object { $_.Substring(5) })
}
