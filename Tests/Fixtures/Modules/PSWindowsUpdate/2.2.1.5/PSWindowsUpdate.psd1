# Test stand-in for PSWindowsUpdate 2.2.1.5: exports, as functions that fail closed, every PSWindowsUpdate command the script calls (File.Tests.ps1 checks that).
@{
    RootModule        = 'PSWindowsUpdate.psm1'
    ModuleVersion     = '2.2.1.5'
    GUID              = '5f2c7a0e-8f0b-4f7e-b7c1-6c1d6a1f0b22'
    Author            = 'One Zero One test fixture'
    Description       = 'Test stand-in for PSWindowsUpdate; changes nothing.'
    PowerShellVersion = '5.1'
    FunctionsToExport = @('Get-WindowsUpdate', 'Install-WindowsUpdate')
    CmdletsToExport   = @()
    AliasesToExport   = @()
    VariablesToExport = @()
}
