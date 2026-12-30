<#
.LINK
    https://learn.microsoft.com/en-us/windows/win32/secauthn/tls-supported-groups-in-windows-11-24h2-and-later
.LINK
    https://learn.microsoft.com/en-us/windows-server/security/tls/manage-tls#display-registered-curves
#>

Set-StrictMode -Version 3.0
$ErrorActionPreference = "Stop"
. "${PSScriptRoot}\..\Utils.ps1"

Show-Output -ForegroundColor Cyan "ECC curves configured for TLS"
Get-TlsEccCurve

Show-Output -ForegroundColor Cyan "All supported ECC curves"
certutil.exe -displayEccCurve
