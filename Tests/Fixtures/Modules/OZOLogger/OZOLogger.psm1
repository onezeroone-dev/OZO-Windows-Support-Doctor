# Test stand-in for OZOLogger. Fails closed: only a stub or a mock may write a message.
Function New-OZOLogger {
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseShouldProcessForStateChangingFunctions', '', Justification = 'Test stand-in that only throws; it changes nothing.')]
    [CmdletBinding()]
    Param ()
    throw "Test stand-in of New-OZOLogger called without a stub or a mock."
}
Export-ModuleMember -Function New-OZOLogger
