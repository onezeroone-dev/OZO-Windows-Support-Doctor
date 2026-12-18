# Static tests: the script file, its fixed contract, and the structure that keeps -WhatIf and the tests safe.

BeforeAll {
    . (Join-Path -Path $PSScriptRoot -ChildPath "..\Support\OZOTestSupport.ps1")
    $script:Ast = Get-OZOScriptAst -Path $script:OZOScriptPath
    $script:Text = [System.IO.File]::ReadAllText($script:OZOScriptPath)
    $script:Functions = @($script:Ast.EndBlock.Statements | Where-Object { $_ -is [System.Management.Automation.Language.FunctionDefinitionAst] })
    $script:FunctionNames = @($script:Functions | ForEach-Object { $_.Name })
    $script:Commands = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.CommandAst] }, $true))

    Function Get-OZOEnclosingFunction {
        # The script function that contains an AST node, or $null at script level
        Param ($Node)
        $Parent = $Node.Parent
        While ($null -ne $Parent -and $Parent -isnot [System.Management.Automation.Language.FunctionDefinitionAst]) { $Parent = $Parent.Parent }
        return $Parent
    }
}

Describe "Script file" {
    It "F1 parses in Windows PowerShell 5.1" {
        $script:Ast | Should -Not -BeNullOrEmpty
    }
    It "F2 parses in PowerShell 7 (D4), which it then refuses to run" {
        # Skipped with a reason, which the runner reports, rather than -Skip, which gives none
        If (-not (Get-Command -Name pwsh -CommandType Application -ErrorAction SilentlyContinue)) { Set-ItResult -Skipped -Because "PowerShell 7 (pwsh) isn't installed on this machine" }
        $Command = '$e = $null; [void][System.Management.Automation.Language.Parser]::ParseFile(''' + $script:OZOScriptPath + ''', [ref]$null, [ref]$e); exit @($e).Count'
        & pwsh -NoProfile -NonInteractive -Command $Command
        $LASTEXITCODE | Should -Be 0
    }
    It "F3 requires elevation on line 1, Windows PowerShell 5.1, the Desktop edition, OZO 1.10.0, OZOFiles 1.3.0 and OZOLogger, but not PSWindowsUpdate (SF1, D4, D5)" {
        (Get-Content -LiteralPath $script:OZOScriptPath -TotalCount 1) | Should -BeExactly "#Requires -RunAsAdministrator"
        $script:Ast.ScriptRequirements.IsElevationRequired | Should -BeTrue
        $script:Ast.ScriptRequirements.RequiredPSVersion | Should -Be ([Version]"5.1")
        @($script:Ast.ScriptRequirements.RequiredPSEditions) | Should -Be @("Desktop")
        @($script:Ast.ScriptRequirements.RequiredModules | ForEach-Object { $_.Name }) | Should -Be @("OZO", "OZOFiles", "OZOLogger") -Because "a missing PSWindowsUpdate fails only the update task (D5)"
        @($script:Ast.ScriptRequirements.RequiredModules | ForEach-Object { [String]$_.Version }) | Should -Be @("1.10.0", "1.3.0", "") -Because "1.1.1 calls functions that OZO 1.10.0 and OZOFiles 1.3.0 added; OZOLogger stays unpinned (SECURITY.md)"
    }
    It "F4 is version 1.1.1 (D5)" {
        $script:Text | Should -Match '(?m)^\s*\.VERSION 1\.1\.1\s*$'
    }
    It "F5 uses strict mode (SF9)" {
        @($script:Ast.EndBlock.Statements | Where-Object { $_.Extent.Text -eq "Set-StrictMode -Version Latest" }).Count | Should -Be 1
    }
    It "F6 is ASCII with CRLF line endings, no tabs or other control characters, and no trailing white space" {
        $Bytes = [System.IO.File]::ReadAllBytes($script:OZOScriptPath)
        @($Bytes | Where-Object { $_ -gt 127 }).Count | Should -Be 0
        @($Bytes | Where-Object { $_ -lt 32 -and $_ -ne 13 -and $_ -ne 10 }).Count | Should -Be 0
        ([Regex]::Matches($script:Text, "(?<!`r)`n")).Count | Should -Be 0
        ([Regex]::Matches($script:Text, "[ ]+`r`n")).Count | Should -Be 0
    }
    It "F7 has comment-based help for every parameter, including SkipNetworkAdapterReset" {
        $Help = $script:Ast.GetHelpContent()
        @($Help.Parameters.Keys) | Should -Contain "REBOOT"
        @($Help.Parameters.Keys) | Should -Contain "SKIPNETWORKADAPTERRESET"
        @($script:Ast.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath }) | Should -Be @("Reboot", "SkipNetworkAdapterReset")
    }
    It "F9 defines no function that OZO or OZOFiles exports, which would shadow the module's copy (1.1.1)" {
        $Exported = @($script:OZODevModuleManifest | ForEach-Object { @((Import-PowerShellDataFile -LiteralPath $_).FunctionsToExport) })
        $Exported | Should -Contain "Invoke-OZO64BitRelaunch" -Because "the manifests are the development modules the script requires"
        @($script:FunctionNames | Where-Object { $Exported -contains $_ }) | Should -BeNullOrEmpty
    }
    It "F8 uses only approved verbs in its function names" {
        $Approved = @(Get-Verb | ForEach-Object { $_.Verb })
        @($script:FunctionNames | Where-Object { $Approved -notcontains ($_ -split "-")[0] }) | Should -BeNullOrEmpty
    }
}

Describe "Structure that keeps the computer safe" {
    It "G1 has no WMI cmdlets (SF1)" {
        @($script:Commands | Where-Object { @("Get-WmiObject", "Invoke-WmiMethod", "gwmi") -contains $_.GetCommandName() }) | Should -BeNullOrEmpty
    }
    It "G2 never reads SystemRoot or windir from the process environment (SF8, L2)" {
        $Variables = @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.VariableExpressionAst] }, $true))
        @($Variables | Where-Object { @("env:SystemRoot", "env:windir", "env:SystemDrive") -contains $_.VariablePath.UserPath }) | Should -BeNullOrEmpty
    }
    It "G3 never calls Start-Process, whose -Wait loses the exit code and which ignores -WhatIf on 5.1 (MF2, SF2)" {
        @($script:Commands | Where-Object { $_.GetCommandName() -eq "Start-Process" }) | Should -BeNullOrEmpty
    }
    It "G4 calls each state-changing command only in a function that supports ShouldProcess and asks it first (MF3)" {
        $Changing = @("Repair-WindowsImage", "Clear-DnsClientCache", "Disable-NetAdapter", "Enable-NetAdapter", "Invoke-CimMethod", "Install-WindowsUpdate", "Restart-Computer")
        $Calls = @($script:Commands | Where-Object { $Changing -contains $_.GetCommandName() })
        $Calls.Count | Should -BeGreaterOrEqual $Changing.Count
        ForEach ($Call in $Calls) {
            $Function = Get-OZOEnclosingFunction -Node $Call
            $Function | Should -Not -BeNullOrEmpty
            $Binding = @($Function.Body.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq "CmdletBinding" })
            $Binding[0].Extent.Text | Should -Match "SupportsShouldProcess = \`$true" -Because ($Call.GetCommandName() + " in " + $Function.Name)
            $Asked = $Function.Body.Extent.Text.IndexOf('$PSCmdlet.ShouldProcess(')
            $Asked | Should -BeGreaterThan -1 -Because ($Function.Name + " asks ShouldProcess")
            ($Function.Body.Extent.StartOffset + $Asked) | Should -BeLessThan $Call.Extent.StartOffset -Because ($Function.Name + " asks before " + $Call.GetCommandName())
        }
    }
    It "G5 starts sfc.exe and gpupdate.exe only after asking ShouldProcess (MF3)" {
        $Starts = @($script:Commands | Where-Object { $_.GetCommandName() -eq "Invoke-OZOProcess" -and $_.Extent.Text -match "sfc\.exe|gpupdate\.exe" })
        $Starts.Count | Should -Be 2
        ForEach ($Call in $Starts) {
            $Function = Get-OZOEnclosingFunction -Node $Call
            ($Function.Body.Extent.StartOffset + $Function.Body.Extent.Text.IndexOf('$PSCmdlet.ShouldProcess(')) | Should -BeLessThan $Call.Extent.StartOffset
        }
    }
    It "G6 declares ConfirmImpact Medium, never High, so that no task starts prompting by default (D5)" {
        $script:Text | Should -Not -Match "ConfirmImpact = 'High'"
        @($script:Ast.ParamBlock.Attributes | Where-Object { $_.TypeName.Name -eq "CmdletBinding" })[0].Extent.Text | Should -Match "ConfirmImpact = 'Medium'"
    }
    It "G7 calls only PSWindowsUpdate commands that the test stand-in exports, so a test can't reach the real module (powershell-pitfalls.md)" {
        $Manifest = Import-PowerShellDataFile -LiteralPath (Join-Path -Path $script:OZOModuleFixture -ChildPath "PSWindowsUpdate\2.2.1.5\PSWindowsUpdate.psd1")
        $Known = @("Add-WUServiceManager", "Enable-WURemoting", "Get-WindowsUpdate", "Get-WUApiVersion", "Get-WUHistory", "Get-WUInstallerStatus", "Get-WUJob", "Get-WULastResults", "Get-WURebootStatus", "Get-WUServiceManager", "Get-WUSettings", "Invoke-WUJob", "Remove-WindowsUpdate", "Remove-WUServiceManager", "Set-WUSettings", "Update-WUModule", "Set-PSWUSettings", "Reset-WUComponents", "Get-WUOfflineMSU", "Get-WUList", "Get-WUInstall", "Install-WindowsUpdate", "Download-WindowsUpdate", "Hide-WindowsUpdate", "UnHide-WindowsUpdate", "Show-WindowsUpdate", "Uninstall-WindowsUpdate", "Clear-WUJob")
        $Used = @($script:Commands | ForEach-Object { $_.GetCommandName() } | Where-Object { $Known -contains $_ } | Sort-Object -Unique)
        $Used.Count | Should -BeGreaterThan 0
        @($Used | Where-Object { @($Manifest.FunctionsToExport) -notcontains $_ }) | Should -BeNullOrEmpty
    }
    It "G8 pins PSWindowsUpdate 2.2.1.5 and its publisher's certificate (D5, M1)" {
        $Function = @($script:Functions | Where-Object { $_.Name -eq "Import-OZOPSWindowsUpdate" })[0]
        $Function.Body.ParamBlock.Extent.Text | Should -Match '\$Version = "2\.2\.1\.5"'
        $Function.Body.ParamBlock.Extent.Text | Should -Match ('"' + $script:OZOPSWUThumbprint + '"')
    }
    It "G9 has no class, so every function can be loaded and mocked on its own (Proposed design)" {
        @($script:Ast.FindAll({ Param ($Node) $Node -is [System.Management.Automation.Language.TypeDefinitionAst] }, $true)) | Should -BeNullOrEmpty
    }
}
