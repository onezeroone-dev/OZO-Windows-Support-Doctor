# Test stand-in for OZOLogger: satisfies "#Requires -Modules OZOLogger" in the sandbox copies. The tests replace New-OZOLogger with a stub or a mock.
@{
    RootModule        = 'OZOLogger.psm1'
    ModuleVersion     = '1.2.1'
    GUID              = '3b0f5bb4-1f4e-4f4e-9d55-0b8f8f6f0a11'
    Author            = 'One Zero One test fixture'
    Description       = 'Test stand-in for OZOLogger; writes nothing to the event log.'
    PowerShellVersion = '5.1'
    FunctionsToExport = @('New-OZOLogger')
    CmdletsToExport   = @()
    AliasesToExport   = @()
    VariablesToExport = @()
}
