<#
.SYNOPSIS
    Create an SSH key directly in the TPM
.DESCRIPTION
    Creates a non-exportable key in the TPM with the Microsoft Platform Crypto Provider,
    and a self-signed certificate for it in the personal certificate store of the current user.
    The public key is saved in the OpenSSH format.
    The key is used through the Pageant of PuTTY-CAC, like the keys of New-SmartCardSSHKey.ps1,
    so PuTTY-CAC has to be installed first.
    It can be installed with Install-Software.ps1, or with either winget or Chocolatey:
    winget install --exact --id NoMoreFood.PuTTY-CAC
    choco install putty-cac

    In contrast to a TPM virtual smart card, the TPM supports ECDSA keys,
    so the key can be of a type that GitHub accepts.
    There is no PIN: the key can be used without prompts by the processes of the current user.
    The key blob is saved in the profile of the user (%LOCALAPPDATA%\Microsoft\Crypto\PCPKSP),
    and it can be loaded only to the TPM of this computer.
    Therefore, the key cannot be used from another computer, and it cannot be used without access to this
    user profile and the TPM, but anyone who can run code as the user (or as an administrator) can use it.
    Use a TPM virtual smart card if a PIN is required.

    Run this as a normal user, since the certificate is stored in the certificate store of the current user.
    After creating the key, start the agent with Start-SmartCardSSHAgent.ps1.
    The key can be listed with Get-TPMSSHKey.ps1 and removed with Remove-TPMSSHKey.ps1.
.PARAMETER KeyName
    Name of the key container and the subject of the certificate.
    It may contain only letters, digits and the characters ".", "_", "@" and "-",
    and it may be at most 64 characters long.
.PARAMETER KeyAlgorithm
    Algorithm of the key: ECDSA_P384 (the default), ECDSA_P256, ECDSA_P521 or RSA.
    The supported algorithms depend on the TPM. P-521 is not supported by many TPMs, and RSA keys
    longer than 2048 bits are not supported by the Windows provider.
    Security/Get-TPMAlgorithm.ps1 shows which ones the TPM and the provider support.
.PARAMETER KeyLength
    Length of the key in bits when the algorithm is RSA. The default is 2048.
    The Windows provider supports only 1024 and 2048 bits, and 2048 bits is not accepted by GitHub.
.PARAMETER Comment
    Comment of the OpenSSH public key
.PARAMETER PublicKeyPath
    Path for the OpenSSH public key.
    The default is `~/.ssh/id_<ecdsa or rsa>_tpm_<computer name>.pub`.
.PARAMETER Force
    Overwrite an existing public key file
.EXAMPLE
    .\New-TPMSSHKey.ps1
.EXAMPLE
    .\New-TPMSSHKey.ps1 -KeyAlgorithm ECDSA_P256
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute("PSReviewUnusedParameter", "Force", Justification="Used in a function")]
[CmdletBinding()]
param(
    [ValidatePattern('^[A-Za-z0-9._@-]{1,64}$')][string]$KeyName = "${env:USERNAME}@$(${env:COMPUTERNAME}.ToLower())_tpm",
    [ValidateSet("ECDSA_P256", "ECDSA_P384", "ECDSA_P521", "RSA")][string]$KeyAlgorithm = "ECDSA_P384",
    [ValidateSet(2048, 3072, 4096)][int]$KeyLength = 2048,
    [ValidatePattern('^\S+$')][string]$Comment = "${env:USERNAME}@$(${env:COMPUTERNAME}.ToLower())_tpm",
    [string]$PublicKeyPath,
    [switch]$Force
)

Set-StrictMode -Version 3.0
. "${PSScriptRoot}\..\Utils.ps1"
. "${PSScriptRoot}\SmartCardUtils.ps1"

function Resolve-PublicKeyPath {
    <#
    .SYNOPSIS
        Get the path of the public key file, and exit if it already exists
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][ValidateSet("ecdsa", "rsa")][string]$FileType
    )
    $Path = $PublicKeyPath
    if (-not $Path) {
        $Path = "${HOME}\.ssh\id_${FileType}_tpm_$(${env:COMPUTERNAME}.ToLower()).pub"
    }
    if ((Test-Path "${Path}") -and (-not $Force)) {
        Show-Information "The public key file `"${Path}`" already exists. Use -Force to overwrite it." -ForegroundColor Red
        exit 1
    }
    return $Path
}

function New-SelfSignedCertificateForKey {
    <#
    .SYNOPSIS
        Create a self-signed certificate for an existing CNG key and add it to the personal store of the user
    .DESCRIPTION
        New-SelfSignedCertificate cannot be used, since it fails with the error NTE_PROV_TYPE_NOT_DEF
        when creating ECDSA keys with a hardware key storage provider.
        Therefore, the key is created beforehand, and the certificate is made for the existing key with the
        certificate enrollment COM interfaces.
    .LINK
        https://learn.microsoft.com/en-us/windows/win32/api/certenroll/nn-certenroll-ix509privatekey
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Provider,
        [Parameter(Mandatory=$true)][string]$Container,
        [Parameter(Mandatory=$true)][string]$HashAlgorithm
    )
    $PrivateKey = New-Object -ComObject X509Enrollment.CX509PrivateKey
    $PrivateKey.ProviderName = $Provider
    # XCN_PROV_NONE, i.e. a CNG provider
    $PrivateKey.ProviderType = 0
    $PrivateKey.KeySpec = 0
    $PrivateKey.ContainerName = $Container
    $PrivateKey.MachineContext = $false
    $PrivateKey.Open()

    $Subject = New-Object -ComObject X509Enrollment.CX500DistinguishedName
    $Subject.Encode("CN=${Container}")
    $Request = New-Object -ComObject X509Enrollment.CX509CertificateRequestCertificate
    # 1 = ContextUser
    $Request.InitializeFromPrivateKey(1, $PrivateKey, "")
    $Request.Subject = $Subject
    $Request.Issuer = $Subject
    $Request.NotBefore = (Get-Date).AddMinutes(-5)
    $Request.NotAfter = (Get-Date).AddYears(10)
    $Hash = New-Object -ComObject X509Enrollment.CObjectId
    # 1 = XCN_CRYPT_HASH_ALG_OID_GROUP_ID
    $Hash.InitializeFromAlgorithmName(1, 0, 0, $HashAlgorithm)
    $Request.SignatureInformation.HashAlgorithm = $Hash
    $KeyUsage = New-Object -ComObject X509Enrollment.CX509ExtensionKeyUsage
    # XCN_CERT_DIGITAL_SIGNATURE_KEY_USAGE
    $KeyUsage.InitializeEncode(0x80)
    $Request.X509Extensions.Add($KeyUsage)
    $Request.Encode()

    $Enrollment = New-Object -ComObject X509Enrollment.CX509Enrollment
    $Enrollment.InitializeFromRequest($Request)
    $Response = $Enrollment.CreateRequest(1)
    # 2 = AllowUntrustedCertificate, 1 = XCN_CRYPT_STRING_BASE64
    $Enrollment.InstallResponse(2, $Response, 1, "")
}

if (Test-Admin) {
    Show-Output "Run this script as a normal user, not elevated." -ForegroundColor Red
    exit 1
}
if (-not (Test-SmartCardSSHRequirement)) {
    exit 1
}
# The default values are not checked by the validation attributes, so check them here.
if ($Comment -notmatch '^\S+$') {
    Show-Output "The comment `"${Comment}`" must not contain whitespace." -ForegroundColor Red
    exit 1
}
if ($KeyName -notmatch '^[A-Za-z0-9._@-]{1,64}$') {
    Show-Output "The key name `"${KeyName}`" may contain only letters, digits and the characters `".`", `"_`", `"@`" and `"-`", and it may be at most 64 characters long. Use -KeyName to give another name." -ForegroundColor Red
    exit 1
}

$PublicKeyPath = Resolve-PublicKeyPath -FileType $(if ($KeyAlgorithm -eq "RSA") { "rsa" } else { "ecdsa" })
$Provider = New-Object System.Security.Cryptography.CngProvider $TPMKSP
if ([System.Security.Cryptography.CngKey]::Exists($KeyName, $Provider)) {
    Show-Output "The TPM already has a key named `"${KeyName}`". Use -KeyName to give another name, or remove the old key with Remove-TPMSSHKey.ps1 first." -ForegroundColor Red
    exit 1
}

$Algorithms = @{
    ECDSA_P256 = @{ Cng = [System.Security.Cryptography.CngAlgorithm]::ECDsaP256; Hash = "SHA256"; Description = "ECDSA P-256" }
    ECDSA_P384 = @{ Cng = [System.Security.Cryptography.CngAlgorithm]::ECDsaP384; Hash = "SHA384"; Description = "ECDSA P-384" }
    ECDSA_P521 = @{ Cng = [System.Security.Cryptography.CngAlgorithm]::ECDsaP521; Hash = "SHA512"; Description = "ECDSA P-521" }
    RSA = @{ Cng = [System.Security.Cryptography.CngAlgorithm]::Rsa; Hash = "SHA256"; Description = "RSA ${KeyLength}" }
}
$Algorithm = $Algorithms[$KeyAlgorithm]

Show-Output "Creating the $($Algorithm.Description) key `"${KeyName}`" in the TPM." -ForegroundColor Cyan
$Parameters = New-Object System.Security.Cryptography.CngKeyCreationParameters
$Parameters.Provider = $Provider
$Parameters.KeyUsage = [System.Security.Cryptography.CngKeyUsages]::Signing
if ($KeyAlgorithm -eq "RSA") {
    $Length = New-Object System.Security.Cryptography.CngProperty "Length", ([BitConverter]::GetBytes([int]$KeyLength)), ([System.Security.Cryptography.CngPropertyOptions]::None)
    $Parameters.Parameters.Add($Length)
}
try {
    $Key = [System.Security.Cryptography.CngKey]::Create($Algorithm.Cng, $KeyName, $Parameters)
    $Key.Dispose()
} catch {
    Show-Output "Creating the key failed: $($_.Exception.Message)" -ForegroundColor Red
    Show-Output "The TPM or the Windows provider may not support this algorithm. Security/Get-TPMAlgorithm.ps1 shows the supported ones. Try another -KeyAlgorithm."
    exit 1
}

try {
    New-SelfSignedCertificateForKey -Provider $TPMKSP -Container $KeyName -HashAlgorithm $Algorithm.Hash
} catch {
    Show-Output "Creating the certificate failed: $($_.Exception.Message)" -ForegroundColor Red
    # Do not leave a key without a certificate in the TPM.
    $OldKey = [System.Security.Cryptography.CngKey]::Open($KeyName, $Provider)
    $OldKey.Delete()
    exit 1
}

# The enrollment does not return the certificate, so find it.
$Cert = Get-ChildItem -Path "Cert:\CurrentUser\My" |
    Where-Object { $_.Subject -eq "CN=${KeyName}" } |
    Where-Object { $KeyInfo = Get-CertificateKeyProvider -Certificate $_; $null -ne $KeyInfo -and $KeyInfo.Provider -eq $TPMKSP -and $KeyInfo.Container -eq $KeyName } |
    Sort-Object -Property NotBefore -Descending |
    Select-Object -First 1
if ($null -eq $Cert) {
    Show-Output "The certificate of the new key was not found in the personal certificate store." -ForegroundColor Red
    exit 1
}
Show-Output "Created the certificate with the thumbprint $($Cert.Thumbprint)."

# Ensure that the key is in the TPM, and not e.g. in a software key store.
$CertKey = Get-CertificateCngKey -Certificate $Cert
if ($null -eq $CertKey -or $CertKey.Provider.Provider -ne $TPMKSP) {
    Show-Output "The private key of the certificate is not in the TPM." -ForegroundColor Red
    exit 1
}

$PublicKey = ConvertTo-OpenSSHPublicKey -Certificate $Cert
Set-Content -Path "${PublicKeyPath}" -Value "${PublicKey} ${Comment}" -Encoding ASCII
New-Item -ItemType Directory -Path "${SmartCardSSHDir}" -Force | Out-Null
@{
    KeyName = $KeyName
    Thumbprint = $Cert.Thumbprint
    PublicKeyPath = $PublicKeyPath
} | ConvertTo-Json | Set-Content -Path "${SmartCardSSHConfig}" -Encoding UTF8

$PublicKeyName = Split-Path -Leaf $PublicKeyPath
$SocketName = Split-Path -Leaf $SmartCardSSHSocket
Show-Output "The public key was saved to `"${PublicKeyPath}`":" -ForegroundColor Green
Show-Output "${PublicKey} ${Comment}"
Show-Output "Add the public key to GitHub, and add the following to the SSH configuration before the other identities:"
Show-Output @"
Host github.com
    IdentityAgent ~/.ssh/agent/${SocketName}
    IdentityFile ~/.ssh/${PublicKeyName}
    IdentitiesOnly yes
"@
Show-Output "Then start the agent with .\Start-SmartCardSSHAgent.ps1"
