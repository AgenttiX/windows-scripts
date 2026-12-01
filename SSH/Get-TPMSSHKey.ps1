<#
.SYNOPSIS
    List the SSH keys on a TPM virtual smart card or directly in the TPM
.DESCRIPTION
    Lists the certificates of the current user whose keys are stored on a TPM virtual smart card
    (created with New-SmartCardSSHKey.ps1) or directly in the TPM (created with New-TPMSSHKey.ps1),
    with the thumbprint, key type and length, SSH fingerprint and key container of each.
    The thumbprint is the value that Remove-TPMSSHKey.ps1 and New-SmartCardSSHKey.ps1 accept with -Thumbprint.
    The SSH fingerprint is the one that GitHub and GitLab show for the key.

    The list is read from the certificate store, so the card is not accessed and no PIN is asked.
    Leftover certificates of destroyed cards are also listed, since their key association remains in the store.
    The key that is used by Start-SmartCardSSHAgent.ps1 is marked.
.EXAMPLE
    .\Get-TPMSSHKey.ps1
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

$Certs = @(Get-TPMKeyCertificate)
if ($Certs.Count -eq 0) {
    Show-Output "No certificates with keys on a TPM virtual smart card or in the TPM were found."
    exit 0
}

foreach ($Entry in $Certs) {
    $IsConfigured = ($null -ne $Config) -and ($Config.Thumbprint -eq $Entry.Thumbprint)
    $Suffix = if ($IsConfigured) { " (used by Start-SmartCardSSHAgent.ps1)" } else { "" }
    Show-Output "$($Entry.Subject)${Suffix}" -ForegroundColor Cyan
    Show-Output "  Storage:     $($Entry.Storage)"
    Show-Output "  Thumbprint:  $($Entry.Thumbprint)"
    Show-Output "  Created:     $($Entry.NotBefore.ToString('yyyy-MM-dd HH:mm'))"
    Show-Output "  Container:   $($Entry.Container)"
    try {
        Show-Output "  Key:         $(Get-CertificateKeyDescription -Certificate $Entry.Certificate)"
        if ((Get-CertificateKeyType -Certificate $Entry.Certificate) -ne "Other") {
            Show-Output "  Fingerprint: $(Get-SSHFingerprint -PublicKey (ConvertTo-OpenSSHPublicKey -Certificate $Entry.Certificate))"
        }
    } catch {
        Show-Output "  The public key could not be read: $($_.Exception.Message)" -ForegroundColor Yellow
    }
}
