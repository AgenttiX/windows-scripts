<#
.SYNOPSIS
    Remove an SSH key from the TPM virtual smart card and from the personal certificate store
.DESCRIPTION
    Deletes the private key from the virtual smart card, and then removes its certificate
    from the personal certificate store of the current user.
    The key is lost permanently. Remove the public key from your Git servers separately.

    By default, the key saved by New-SmartCardSSHKey.ps1 is removed, and also its public key file
    and the configuration of Start-SmartCardSSHAgent.ps1.
    Other keys can be removed with -Thumbprint. The keys can be listed with Get-SmartCardSSHKey.ps1.

    If the card of the key no longer exists, e.g. because it was destroyed,
    only the leftover certificate is removed.

    Run this as a normal user. Windows may ask for the PIN of the virtual smart card.
    Stop the agent with Start-SmartCardSSHAgent.ps1 -Stop before removing the key that it uses.
.PARAMETER Thumbprint
    Thumbprint of the certificate to remove. The default is the key saved by New-SmartCardSSHKey.ps1.
.PARAMETER KeepFiles
    Keep the public key file and the configuration of the agent script
    when removing the key saved by New-SmartCardSSHKey.ps1.
.EXAMPLE
    .\Remove-SmartCardSSHKey.ps1
.EXAMPLE
    .\Remove-SmartCardSSHKey.ps1 -Thumbprint "3F7A9C2E81D45B06E9C3A7F1D28B54E0C6A91F3D"
#>

[CmdletBinding(SupportsShouldProcess=$true, ConfirmImpact="High")]
param(
    [ValidatePattern('^[0-9A-Fa-f]{40}$')][string]$Thumbprint,
    [switch]$KeepFiles
)

Set-StrictMode -Version 3.0
. "${PSScriptRoot}\..\Utils.ps1"
. "${PSScriptRoot}\SmartCardUtils.ps1"

if (Test-Admin) {
    Show-Output "Run this script as a normal user, not elevated." -ForegroundColor Red
    exit 1
}

$Certs = @(Get-SmartCardCertificate)

# The configuration may be missing, so it is optional here.
$Config = $null
if (Test-Path "${SmartCardSSHConfig}") {
    $Config = Get-SmartCardSSHConfig
}

if (-not $Thumbprint) {
    if ($null -eq $Config) {
        Show-Output "The configuration was not found at `"${SmartCardSSHConfig}`". Give the certificate with -Thumbprint. The certificates can be listed with Get-SmartCardSSHKey.ps1." -ForegroundColor Red
        exit 1
    }
    $Thumbprint = $Config.Thumbprint
}
$Thumbprint = $Thumbprint.ToUpper()

# Only certificates whose keys are on a smart card are removed, so e.g. a software key cannot be removed by mistake.
$Entry = $Certs | Where-Object { $_.Thumbprint -eq $Thumbprint } | Select-Object -First 1
if ($null -eq $Entry) {
    Show-Output "The certificate `"${Thumbprint}`" was not found among the certificates with keys on a smart card. They can be listed with Get-SmartCardSSHKey.ps1." -ForegroundColor Red
    exit 1
}
$Cert = $Entry.Certificate

if (Get-Process -Name "pageant" -ErrorAction SilentlyContinue) {
    Show-Output "Pageant is running. It may keep using the key until it is stopped with Start-SmartCardSSHAgent.ps1 -Stop." -ForegroundColor Yellow
}

if (-not $PSCmdlet.ShouldProcess("$($Entry.Subject) (${Thumbprint})", "Delete the key from the smart card and remove the certificate")) {
    exit 0
}

# The key is deleted before the certificate, since the certificate is needed for finding the key.
$Key = $null
try {
    $Key = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Cert)
} catch {
    # The card may no longer exist.
    Show-Output "The private key could not be opened: $($_.Exception.Message)" -ForegroundColor Yellow
}
if ($null -ne $Key -and $Key -is [System.Security.Cryptography.RSACng] -and $Key.Key.Provider.Provider -eq $SmartCardKSP) {
    Show-Output "Deleting the key from the smart card. Enter the PIN of the card if asked." -ForegroundColor Cyan
    try {
        $Key.Key.Delete()
    } catch {
        Show-Output "Deleting the key failed: $($_.Exception.Message)" -ForegroundColor Red
        Show-Output "The certificate was not removed."
        exit 1
    }
    Show-Output "Deleted the key from the smart card."
} else {
    Show-Output "The key is not available on a smart card, so only the certificate is removed." -ForegroundColor Yellow
}

Remove-Item -Path "Cert:\CurrentUser\My\${Thumbprint}"
Show-Output "Removed the certificate ${Thumbprint} from the personal certificate store."

if ($null -ne $Config -and $Config.Thumbprint -eq $Thumbprint -and -not $KeepFiles) {
    if ($Config.PublicKeyPath -and (Test-Path "$($Config.PublicKeyPath)")) {
        Remove-Item -Path "$($Config.PublicKeyPath)"
        Show-Output "Removed the public key file `"$($Config.PublicKeyPath)`"."
    }
    Remove-Item -Path "${SmartCardSSHConfig}"
    Show-Output "Removed the configuration `"${SmartCardSSHConfig}`"."
}
Show-Output "Remember to remove the public key from GitHub, GitLab and other servers where you added it." -ForegroundColor Cyan
