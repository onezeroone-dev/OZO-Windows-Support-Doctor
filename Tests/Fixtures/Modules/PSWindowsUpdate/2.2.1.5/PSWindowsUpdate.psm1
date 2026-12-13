# Test stand-in for PSWindowsUpdate 2.2.1.5. In the real module, Install-WindowsUpdate is an alias of the Get-WindowsUpdate cmdlet, which reads the name it was called by.
Function Get-WindowsUpdate {
    [CmdletBinding()]
    Param ()
    throw "Test stand-in of Get-WindowsUpdate called without a stub or a mock."
}
Function Install-WindowsUpdate {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSReviewUnusedParameter', '', Justification = 'Test stand-in: the parameters exist so that calls and mocks bind as they do with the real module; the body only throws.')]
    [CmdletBinding()]
    Param ([Switch] $AcceptAll, [Switch] $IgnoreReboot)
    throw "Test stand-in of Install-WindowsUpdate called without a stub or a mock."
}
Export-ModuleMember -Function Get-WindowsUpdate, Install-WindowsUpdate
