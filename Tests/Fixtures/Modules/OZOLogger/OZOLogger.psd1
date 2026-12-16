# Test stand-in for OZOLogger: satisfies "#Requires -Modules OZOLogger" in the sandbox copies, and OZOFiles' RequiredModules, which names the real module's GUID. The tests replace New-OZOLogger with a stub or a mock.
@{
    RootModule        = 'OZOLogger.psm1'
    ModuleVersion     = '1.2.1'
    GUID              = 'bfac40de-f4c1-4607-b0e6-ebd1ce8ca9a3'
    Author            = 'One Zero One test fixture'
    Description       = 'Test stand-in for OZOLogger; writes nothing to the event log.'
    PowerShellVersion = '5.1'
    FunctionsToExport = @('New-OZOLogger')
    CmdletsToExport   = @()
    AliasesToExport   = @()
    VariablesToExport = @()
}
