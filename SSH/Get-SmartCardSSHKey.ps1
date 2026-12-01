<#
.SYNOPSIS
    List the SSH keys on the TPM virtual smart card
.DESCRIPTION
    Lists the certificates of the current user whose keys are stored with the smart card key storage provider,
    with the thumbprint, key length, SSH fingerprint and key container of each.
    The thumbprint is the value that Remove-SmartCardSSHKey.ps1 and New-SmartCardSSHKey.ps1 accept with -Thumbprint.
    The SSH fingerprint is the one that GitHub and GitLab show for the key.

    The list is read from the certificate store, so the card is not accessed and no PIN is asked.
    Leftover certificates of destroyed cards are also listed, since their key association remains in the store.
    The key that is used by Start-SmartCardSSHAgent.ps1 is marked.
.EXAMPLE
    .\Get-SmartCardSSHKey.ps1
#>

[CmdletBinding()]
param()

Set-StrictMode -Version 3.0
. "${PSScriptRoot}\..\Utils.ps1"
. "${PSScriptRoot}\SmartCardUtils.ps1"

function Get-SSHFingerprint {
    <#
    .SYNOPSIS
        Get the SHA256 fingerprint of an OpenSSH public key, in the format shown by ssh-keygen -l
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][string]$PublicKey
    )
    $Blob = [Convert]::FromBase64String(($PublicKey -split " ")[1])
    $Sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $Hash = $Sha.ComputeHash($Blob)
    } finally {
        $Sha.Dispose()
    }
    return "SHA256:" + [Convert]::ToBase64String($Hash).TrimEnd("=")
}

# The configuration may be missing, so it is optional here.
$Config = $null
if (Test-Path "${SmartCardSSHConfig}") {
    $Config = Get-SmartCardSSHConfig
}

$Certs = @(Get-SmartCardCertificate)
if ($Certs.Count -eq 0) {
    Show-Output "No certificates with keys on a smart card were found."
    exit 0
}

foreach ($Entry in $Certs) {
    $IsConfigured = ($null -ne $Config) -and ($Config.Thumbprint -eq $Entry.Thumbprint)
    $Suffix = if ($IsConfigured) { " (used by Start-SmartCardSSHAgent.ps1)" } else { "" }
    Show-Output "$($Entry.Subject)${Suffix}" -ForegroundColor Cyan
    Show-Output "  Thumbprint:  $($Entry.Thumbprint)"
    Show-Output "  Created:     $($Entry.NotBefore.ToString('yyyy-MM-dd HH:mm'))"
    Show-Output "  Container:   $($Entry.Container)"
    try {
        $RSA = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Entry.Certificate)
        if ($null -eq $RSA) {
            Show-Output "  Key:         not an RSA key"
        } else {
            Show-Output "  Key length:  $($RSA.KeySize) bits"
            Show-Output "  Fingerprint: $(Get-SSHFingerprint -PublicKey (ConvertTo-OpenSSHPublicKey -Certificate $Entry.Certificate))"
        }
    } catch {
        Show-Output "  The public key could not be read: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}
