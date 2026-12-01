<#
.SYNOPSIS
    Shared helpers for the TPM virtual smart card SSH scripts
.DESCRIPTION
    The key on the TPM virtual smart card is loaded to the Pageant of PuTTY-CAC
    using its certificate in the Windows certificate store.
    The OpenSSH of Git for Windows accesses Pageant through ssh-pageant,
    which is included in Git for Windows.
.LINK
    https://github.com/NoMoreFood/putty-cac
.LINK
    https://github.com/cuviper/ssh-pageant
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute(
    "PSUseDeclaredVarsMoreThanAssignments",
    "SmartCardSSHSocket",
    Justification="Used in scripts"
)]
param()

$GitUsrBin = "${env:ProgramFiles}\Git\usr\bin"
$PuTTYDir = "${env:ProgramFiles}\PuTTY"
$Pageant = "${PuTTYDir}\pageant.exe"
$SmartCardKSP = "Microsoft Smart Card Key Storage Provider"
$TPMKSP = "Microsoft Platform Crypto Provider"
$SmartCardSSHDir = "${env:LOCALAPPDATA}\SmartCardSSH"
$SmartCardSSHConfig = "${SmartCardSSHDir}\config.json"
# The ~/.ssh/agent directory is also used by OpenSSH for the default agent sockets.
# The path must be short, since Unix socket paths are limited to about 108 characters.
$SmartCardSSHSocket = "${HOME}\.ssh\agent\tpm-vsc.sock"

function Get-SmartCardReader {
    <#
    .SYNOPSIS
        List the PC/SC smart card reader names
    .LINK
        https://learn.microsoft.com/en-us/windows/win32/api/winscard/nf-winscard-scardlistreadersw
    #>
    [OutputType([string[]])]
    param()

    if (-not ("SmartCardSSH.WinSCard" -as [type])) {
        Add-Type -Namespace "SmartCardSSH" -Name "WinSCard" -MemberDefinition @"
[DllImport("winscard.dll")]
public static extern int SCardEstablishContext(uint dwScope, IntPtr pvReserved1, IntPtr pvReserved2, out IntPtr phContext);
[DllImport("winscard.dll")]
public static extern int SCardReleaseContext(IntPtr hContext);
[DllImport("winscard.dll", CharSet = CharSet.Unicode)]
public static extern int SCardListReadersW(IntPtr hContext, string mszGroups, char[] mszReaders, ref uint pcchReaders);
"@
    }
    # SCARD_SCOPE_USER
    $Context = [IntPtr]::Zero
    $Result = [SmartCardSSH.WinSCard]::SCardEstablishContext(0, [IntPtr]::Zero, [IntPtr]::Zero, [ref]$Context)
    if ($Result -ne 0) {
        throw ("SCardEstablishContext failed with 0x{0:X8}" -f $Result)
    }
    try {
        [uint32]$Length = 0
        $Result = [SmartCardSSH.WinSCard]::SCardListReadersW($Context, $null, $null, [ref]$Length)
        # SCARD_E_NO_READERS_AVAILABLE
        if ($Result -eq 0x8010002E) {
            return @()
        }
        if ($Result -ne 0) {
            throw ("SCardListReaders failed with 0x{0:X8}" -f $Result)
        }
        $Buffer = New-Object char[] $Length
        $Result = [SmartCardSSH.WinSCard]::SCardListReadersW($Context, $null, $Buffer, [ref]$Length)
        if ($Result -ne 0) {
            throw ("SCardListReaders failed with 0x{0:X8}" -f $Result)
        }
        return @((New-Object string (, $Buffer)).Split([char]0) | Where-Object { $_ -ne "" })
    } finally {
        [void][SmartCardSSH.WinSCard]::SCardReleaseContext($Context)
    }
}

function Get-ElevateCommand {
    <#
    .SYNOPSIS
        Get the command for re-running a script elevated with the same arguments
    .DESCRIPTION
        Elevate in Utils.ps1 does not pass the arguments of the script on to the elevated process.
        The values are single-quoted, so they must not contain quotes.
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][string]$ScriptPath,
        [Parameter(Mandatory=$true)][AllowEmptyCollection()][System.Collections.IDictionary]$BoundParameters
    )
    $Arguments = @()
    foreach ($Parameter in $BoundParameters.GetEnumerator()) {
        if ($Parameter.Key -eq "Elevated") {
            continue
        }
        if ($Parameter.Value -is [System.Management.Automation.SwitchParameter]) {
            if ($Parameter.Value.IsPresent) {
                $Arguments += "-$($Parameter.Key)"
            }
        } else {
            $Arguments += "-$($Parameter.Key) '$($Parameter.Value)'"
        }
    }
    return ("& '{0}' {1}" -f ($ScriptPath, ($Arguments -join " "))).TrimEnd()
}

function Get-TPMVirtualSmartCardDevice {
    <#
    .SYNOPSIS
        List the TPM virtual smart cards
    .DESCRIPTION
        The name of the card is the friendly name of its reader device,
        but the PC/SC reader name is of the format "Microsoft Virtual Smart Card <n>".
        The PC/SC reader name is determined from the child devices of the reader device.
    #>
    [OutputType([PSCustomObject[]])]
    param()
    $Devices = @(Get-PnpDevice -InstanceId "ROOT\SMARTCARDREADER\*" -ErrorAction SilentlyContinue)
    foreach ($Device in $Devices) {
        $ReaderName = $null
        $Children = Get-PnpDeviceProperty -InstanceId $Device.InstanceId -KeyName "DEVPKEY_Device_Children" -ErrorAction SilentlyContinue
        if ($null -ne $Children -and $null -ne $Children.Data) {
            foreach ($Child in $Children.Data) {
                if ($Child -match "&(Microsoft_Virtual_Smart_Card_\d+)_SCFILTER") {
                    $ReaderName = $Matches[1].Replace("_", " ")
                    break
                }
            }
        }
        [PSCustomObject]@{
            Name = $Device.FriendlyName
            InstanceId = $Device.InstanceId
            ReaderName = $ReaderName
            Status = $Device.Status
        }
    }
}

function Get-SmartCardSSHConfig {
    <#
    .SYNOPSIS
        Load the configuration saved by New-SmartCardSSHKey.ps1
    #>
    [OutputType([PSCustomObject])]
    param()
    if (-not (Test-Path "${SmartCardSSHConfig}")) {
        throw "The configuration was not found at `"${SmartCardSSHConfig}`". Run New-SmartCardSSHKey.ps1 first."
    }
    return Get-Content -Path "${SmartCardSSHConfig}" -Raw | ConvertFrom-Json
}

function Get-CertificateKeyProvider {
    <#
    .SYNOPSIS
        Get the key storage provider and the key container name saved in a certificate
    .DESCRIPTION
        This reads the key association stored with the certificate in the certificate store,
        so it works also when the key is not available, e.g. because the card has been destroyed.
        Returns $null if the certificate has no key association.
    .LINK
        https://learn.microsoft.com/en-us/windows/win32/api/wincrypt/ns-wincrypt-crypt_key_prov_info
    #>
    [OutputType([PSCustomObject])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    if (-not ("SmartCardSSH.CertProperty" -as [type])) {
        Add-Type -Namespace "SmartCardSSH" -Name "CertProperty" -MemberDefinition @"
[DllImport("crypt32.dll", SetLastError = true)]
public static extern bool CertGetCertificateContextProperty(IntPtr pCertContext, uint dwPropId, IntPtr pvData, ref uint pcbData);
"@
    }
    # CERT_KEY_PROV_INFO_PROP_ID
    $PropertyId = 2
    [uint32]$Size = 0
    if (-not [SmartCardSSH.CertProperty]::CertGetCertificateContextProperty($Certificate.Handle, $PropertyId, [IntPtr]::Zero, [ref]$Size)) {
        return $null
    }
    $Buffer = [System.Runtime.InteropServices.Marshal]::AllocHGlobal([int]$Size)
    try {
        if (-not [SmartCardSSH.CertProperty]::CertGetCertificateContextProperty($Certificate.Handle, $PropertyId, $Buffer, [ref]$Size)) {
            return $null
        }
        # The first two fields of CRYPT_KEY_PROV_INFO are the container name and the provider name.
        $ContainerPointer = [System.Runtime.InteropServices.Marshal]::ReadIntPtr($Buffer, 0)
        $ProviderPointer = [System.Runtime.InteropServices.Marshal]::ReadIntPtr($Buffer, [IntPtr]::Size)
        return [PSCustomObject]@{
            Container = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($ContainerPointer)
            Provider = [System.Runtime.InteropServices.Marshal]::PtrToStringUni($ProviderPointer)
        }
    } finally {
        [System.Runtime.InteropServices.Marshal]::FreeHGlobal($Buffer)
    }
}

function Get-TPMKeyCertificate {
    <#
    .SYNOPSIS
        List the certificates of the current user whose keys are on a TPM virtual smart card or directly in the TPM
    .DESCRIPTION
        The key does not have to be available, so certificates of destroyed cards are also listed.
        The Storage property is "TPM virtual smart card" or "TPM".
        Only self-signed certificates are listed, like the ones created by the SSH key scripts,
        so that e.g. the certificates issued by a domain CA are not listed or removed by mistake.
    #>
    [OutputType([PSCustomObject[]])]
    param()
    foreach ($Cert in Get-ChildItem -Path "Cert:\CurrentUser\My") {
        if (-not $Cert.HasPrivateKey -or $Cert.Subject -ne $Cert.Issuer) {
            continue
        }
        $KeyInfo = Get-CertificateKeyProvider -Certificate $Cert
        if ($null -eq $KeyInfo -or @($SmartCardKSP, $TPMKSP) -notcontains $KeyInfo.Provider) {
            continue
        }
        [PSCustomObject]@{
            Thumbprint = $Cert.Thumbprint
            Subject = $Cert.Subject
            NotBefore = $Cert.NotBefore
            Container = $KeyInfo.Container
            Storage = if ($KeyInfo.Provider -eq $SmartCardKSP) { "TPM virtual smart card" } else { "TPM" }
            Certificate = $Cert
        }
    }
}

function ConvertTo-MsysPath {
    <#
    .SYNOPSIS
        Convert a Windows path to the format used by the OpenSSH of Git for Windows
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][string]$Path
    )
    return (& "${GitUsrBin}\cygpath.exe" -u "${Path}")
}

function Get-CertificateKeyType {
    <#
    .SYNOPSIS
        Get the type of the public key of a certificate: "RSA", "ECDSA", or "Other"
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    switch ($Certificate.PublicKey.Oid.Value) {
        "1.2.840.113549.1.1.1" { return "RSA" }
        "1.2.840.10045.2.1" { return "ECDSA" }
        default { return "Other" }
    }
}

function Get-CertificateKeyDescription {
    <#
    .SYNOPSIS
        Get a short description of the public key of a certificate, e.g. "RSA 2048" or "ECDSA P-256"
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    switch (Get-CertificateKeyType -Certificate $Certificate) {
        "RSA" {
            $RSA = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
            return "RSA $($RSA.KeySize)"
        }
        "ECDSA" {
            $ECDsa = [System.Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPublicKey($Certificate)
            return "ECDSA P-$($ECDsa.KeySize)"
        }
        default { return "unsupported key type $($Certificate.PublicKey.Oid.FriendlyName)" }
    }
}

function Get-CertificateCngKey {
    <#
    .SYNOPSIS
        Open the private key of a certificate as a CNG key
    .DESCRIPTION
        Returns $null if the key is not a CNG key of a supported type.
        Throws if the key cannot be opened, e.g. because the card no longer exists.
    #>
    [OutputType([System.Security.Cryptography.CngKey])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    switch (Get-CertificateKeyType -Certificate $Certificate) {
        "RSA" {
            $Algorithm = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
            if ($Algorithm -is [System.Security.Cryptography.RSACng]) {
                return $Algorithm.Key
            }
        }
        "ECDSA" {
            $Algorithm = [System.Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPrivateKey($Certificate)
            if ($Algorithm -is [System.Security.Cryptography.ECDsaCng]) {
                return $Algorithm.Key
            }
        }
    }
    return $null
}

function ConvertTo-OpenSSHPublicKey {
    <#
    .SYNOPSIS
        Convert the public key of a certificate to the OpenSSH public key format
    .DESCRIPTION
        RSA keys and ECDSA keys of the curves P-256, P-384 and P-521 are supported.
    .LINK
        https://datatracker.ietf.org/doc/html/rfc4253#section-6.6
    .LINK
        https://datatracker.ietf.org/doc/html/rfc5656#section-3.1
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.X509Certificates.X509Certificate2]$Certificate
    )
    $Stream = New-Object System.IO.MemoryStream
    $WriteBlock = {
        param([byte[]]$Data)
        $LengthBytes = [BitConverter]::GetBytes([uint32]$Data.Length)
        [Array]::Reverse($LengthBytes)
        $Stream.Write($LengthBytes, 0, 4)
        $Stream.Write($Data, 0, $Data.Length)
    }
    $WriteString = {
        param([string]$Text)
        & $WriteBlock ([System.Text.Encoding]::ASCII.GetBytes($Text))
    }
    $WriteMpint = {
        param([byte[]]$Data)
        # An mpint with the most significant bit set must be prefixed with a zero byte.
        if ($Data[0] -band 0x80) {
            $Data = [byte[]](, 0 + $Data)
        }
        & $WriteBlock $Data
    }

    $KeyType = Get-CertificateKeyType -Certificate $Certificate
    if ($KeyType -eq "RSA") {
        $RSA = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
        $Parameters = $RSA.ExportParameters($false)
        $Algorithm = "ssh-rsa"
        & $WriteString $Algorithm
        & $WriteMpint $Parameters.Exponent
        & $WriteMpint $Parameters.Modulus
    } elseif ($KeyType -eq "ECDSA") {
        $ECDsa = [System.Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPublicKey($Certificate)
        if (@(256, 384, 521) -notcontains $ECDsa.KeySize) {
            throw "The elliptic curve of the certificate is not supported. Only P-256, P-384 and P-521 are."
        }
        $Parameters = $ECDsa.ExportParameters($false)
        $Curve = "nistp$($ECDsa.KeySize)"
        $Algorithm = "ecdsa-sha2-${Curve}"
        & $WriteString $Algorithm
        & $WriteString $Curve
        # The uncompressed point: 0x04 followed by the fixed-length X and Y coordinates.
        & $WriteBlock ([byte[]](, 4 + $Parameters.Q.X + $Parameters.Q.Y))
    } else {
        throw "The certificate has a public key of an unsupported type: $($Certificate.PublicKey.Oid.FriendlyName)."
    }
    return "${Algorithm} " + [Convert]::ToBase64String($Stream.ToArray())
}

function Test-SmartCardSSHRequirement {
    <#
    .SYNOPSIS
        Check that PuTTY-CAC and Git for Windows are installed
    #>
    [OutputType([bool])]
    param()
    if (-not ((Test-Path "${GitUsrBin}\ssh-pageant.exe") -and (Test-Path "${GitUsrBin}\ssh-add.exe"))) {
        Show-Information "Git for Windows was not found at `"${GitUsrBin}`"." -ForegroundColor Red
        return $false
    }
    # The regular PuTTY is installed to the same directory, so check that Pageant supports CAPI certificates.
    $IsPuTTYCAC = $false
    if (Test-Path "${Pageant}") {
        $PageantContent = [System.Text.Encoding]::ASCII.GetString([System.IO.File]::ReadAllBytes($Pageant))
        $IsPuTTYCAC = $PageantContent.Contains("CAPI:") -and $PageantContent.Contains("forcepincache")
    }
    if (-not $IsPuTTYCAC) {
        Show-Information "PuTTY-CAC was not found at `"${PuTTYDir}`". Install it with Install-Software.ps1, or with either of:" -ForegroundColor Red
        Show-Information "winget install --exact --id NoMoreFood.PuTTY-CAC"
        Show-Information "choco install putty-cac"
        return $false
    }
    return $true
}
