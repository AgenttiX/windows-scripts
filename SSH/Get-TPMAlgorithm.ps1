<#
.SYNOPSIS
    List the cryptographic algorithms supported by the TPM
.DESCRIPTION
    Queries the TPM through the TPM Base Services of Windows with the read-only commands
    TPM2_GetCapability and TPM2_TestParms, and lists the information of the TPM,
    its algorithms, its elliptic curves and the RSA key lengths that it accepts.
    The TPM is only asked what it supports, and no keys are created in it by this part.
    This works as a normal user.

    Windows accesses the TPM through the Microsoft Platform Crypto Provider, which may support less than the TPM.
    Therefore, the script also tests which SSH key types the provider accepts, by creating temporary keys
    that are not saved. The key types that New-TPMSSHKey.ps1 can create are the ones supported by both.

    Key types supported by a TPM virtual smart card are a separate matter,
    since the card may support less than the TPM.
.EXAMPLE
    .\Get-TPMAlgorithm.ps1
.LINK
    https://trustedcomputinggroup.org/resource/tpm-library-specification/
#>

[CmdletBinding()]
param()

Set-StrictMode -Version 3.0
. "${PSScriptRoot}\..\Utils.ps1"
. "${PSScriptRoot}\SmartCardUtils.ps1"

if (-not ("TPMTools.Tbs" -as [type])) {
    Add-Type -Namespace "TPMTools" -Name "Tbs" -MemberDefinition @"
[DllImport("tbs.dll")]
public static extern uint Tbsi_Context_Create(uint[] pContextParams, out IntPtr phContext);
[DllImport("tbs.dll")]
public static extern uint Tbsip_Submit_Command(IntPtr hContext, uint locality, uint priority, byte[] pabCommand, uint cbCommand, byte[] pabResult, ref uint pcbResult);
[DllImport("tbs.dll")]
public static extern uint Tbsip_Context_Close(IntPtr hContext);
"@
}

$AlgorithmNames = @{
    0x0001 = "RSA"; 0x0003 = "TDES"; 0x0004 = "SHA1"; 0x0005 = "HMAC"; 0x0006 = "AES"; 0x0007 = "MGF1"
    0x0008 = "KEYEDHASH"; 0x000A = "XOR"; 0x000B = "SHA256"; 0x000C = "SHA384"; 0x000D = "SHA512"
    0x0012 = "SM3_256"; 0x0013 = "SM4"; 0x0014 = "RSASSA"; 0x0015 = "RSAES"; 0x0016 = "RSAPSS"; 0x0017 = "OAEP"
    0x0018 = "ECDSA"; 0x0019 = "ECDH"; 0x001A = "ECDAA"; 0x001B = "SM2"; 0x001C = "ECSCHNORR"; 0x001D = "ECMQV"
    0x0020 = "KDF1_SP800_56A"; 0x0021 = "KDF2"; 0x0022 = "KDF1_SP800_108"; 0x0023 = "ECC"; 0x0025 = "SYMCIPHER"
    0x0026 = "CAMELLIA"; 0x0027 = "SHA3_256"; 0x0028 = "SHA3_384"; 0x0029 = "SHA3_512"
    0x0040 = "CTR"; 0x0041 = "OFB"; 0x0042 = "CBC"; 0x0043 = "CFB"; 0x0044 = "ECB"
}
$AlgorithmCategories = [ordered]@{
    "Asymmetric" = @("RSA", "ECC")
    "Signatures" = @("RSASSA", "RSAPSS", "ECDSA", "ECDAA", "SM2", "ECSCHNORR")
    "Encryption and key exchange" = @("RSAES", "OAEP", "ECDH", "ECMQV")
    "Hashes" = @("SHA1", "SHA256", "SHA384", "SHA512", "SHA3_256", "SHA3_384", "SHA3_512", "SM3_256")
    "Symmetric ciphers" = @("TDES", "AES", "SM4", "CAMELLIA", "SYMCIPHER")
    "Cipher modes" = @("CTR", "OFB", "CBC", "CFB", "ECB")
    "Other" = @("HMAC", "MGF1", "KEYEDHASH", "XOR", "KDF1_SP800_56A", "KDF2", "KDF1_SP800_108")
}
$CurveNames = @{
    0x0001 = "NIST P-192"; 0x0002 = "NIST P-224"; 0x0003 = "NIST P-256"; 0x0004 = "NIST P-384"
    0x0005 = "NIST P-521"; 0x0010 = "BN P-256"; 0x0011 = "BN P-638"; 0x0020 = "SM2 P-256"
}

function ConvertTo-BigEndian {
    <#
    .SYNOPSIS
        Convert an integer to the big-endian byte order that the TPM uses
    #>
    [OutputType([byte[]])]
    param(
        [Parameter(Mandatory=$true)][uint32]$Value,
        [Parameter(Mandatory=$true)][ValidateSet(2, 4)][int]$Size
    )
    $Bytes = [BitConverter]::GetBytes($Value)
    [Array]::Reverse($Bytes)
    # GetBytes of a 32-bit value returns 4 bytes, and the last ones are the least significant.
    return [byte[]]$Bytes[(4 - $Size)..3]
}

function Read-BigEndian {
    <#
    .SYNOPSIS
        Read a big-endian unsigned integer from a byte array
    #>
    [OutputType([uint32])]
    param(
        [Parameter(Mandatory=$true)][byte[]]$Data,
        [Parameter(Mandatory=$true)][int]$Offset,
        [Parameter(Mandatory=$true)][ValidateSet(2, 4)][int]$Size
    )
    [uint32]$Value = 0
    for ($i = 0; $i -lt $Size; $i++) {
        $Value = $Value * 256 + $Data[$Offset + $i]
    }
    return $Value
}

function Invoke-TPMCommand {
    <#
    .SYNOPSIS
        Send a TPM 2.0 command without sessions to the TPM through TBS
    .OUTPUTS
        A custom object with the properties ResponseCode (the TPM response code) and Data (the whole response),
        or $null if TBS could not send the command.
    #>
    [OutputType([PSCustomObject])]
    param(
        [Parameter(Mandatory=$true)][uint32]$CommandCode,
        [Parameter(Mandatory=$true)][AllowEmptyCollection()][byte[]]$Parameters
    )
    $Payload = (ConvertTo-BigEndian $CommandCode 4) + $Parameters
    # TPM_ST_NO_SESSIONS, the size of the whole command, the command code and the parameters
    $Command = (ConvertTo-BigEndian 0x8001 2) + (ConvertTo-BigEndian (6 + $Payload.Length) 4) + $Payload
    $Response = New-Object byte[] 8192
    [uint32]$ResponseSize = $Response.Length
    $Status = [TPMTools.Tbs]::Tbsip_Submit_Command($script:TbsContext, 0, 200, $Command, [uint32]$Command.Length, $Response, [ref]$ResponseSize)
    if ($Status -ne 0 -or $ResponseSize -lt 10) {
        return $null
    }
    return [PSCustomObject]@{
        ResponseCode = Read-BigEndian $Response 6 4
        Data = [byte[]]$Response[0..($ResponseSize - 1)]
    }
}

function Get-TPMCapability {
    <#
    .SYNOPSIS
        Run TPM2_GetCapability and return the response data after the capability header, or $null on failure
    #>
    [OutputType([byte[]])]
    param(
        [Parameter(Mandatory=$true)][uint32]$Capability,
        [Parameter(Mandatory=$true)][uint32]$Property,
        [Parameter(Mandatory=$true)][uint32]$Count
    )
    $Parameters = (ConvertTo-BigEndian $Capability 4) + (ConvertTo-BigEndian $Property 4) + (ConvertTo-BigEndian $Count 4)
    $Result = Invoke-TPMCommand -CommandCode 0x17A -Parameters $Parameters
    if ($null -eq $Result -or $Result.ResponseCode -ne 0) {
        return $null
    }
    # The header is 10 bytes, followed by moreData (1 byte) and the capability (4 bytes).
    return [byte[]]$Result.Data[15..($Result.Data.Length - 1)]
}

function Get-TPMProperty {
    <#
    .SYNOPSIS
        Read a fixed TPM property
    #>
    [OutputType([uint32])]
    param(
        [Parameter(Mandatory=$true)][uint32]$Property
    )
    $Data = Get-TPMCapability -Capability 6 -Property $Property -Count 1
    # The data is the number of properties (4 bytes), and then the property and its value (4 bytes each).
    if ($null -eq $Data -or $Data.Length -lt 12 -or (Read-BigEndian $Data 4 4) -ne $Property) {
        return [uint32]0
    }
    return Read-BigEndian $Data 8 4
}

function ConvertTo-AsciiText {
    <#
    .SYNOPSIS
        Convert a 32-bit TPM property value to the 4 ASCII characters that it contains
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][uint32]$Value
    )
    $Bytes = [BitConverter]::GetBytes($Value)
    [Array]::Reverse($Bytes)
    return ([System.Text.Encoding]::ASCII.GetString($Bytes)).Trim([char]0, " ")
}

function Test-TPMParameter {
    <#
    .SYNOPSIS
        Ask the TPM whether it supports the parameters of an asymmetric key with TPM2_TestParms
    #>
    [OutputType([bool])]
    param(
        [Parameter(Mandatory=$true)][ValidateSet("RSA", "ECC")][string]$Type,
        [Parameter(Mandatory=$true)][uint32]$Size
    )
    # TPM_ALG_NULL is 0x0010. The symmetric algorithm and the scheme are not used.
    if ($Type -eq "RSA") {
        # TPM_ALG_RSA, the symmetric algorithm, the scheme, the key length and the default exponent
        $Parameters = (ConvertTo-BigEndian 0x0001 2) + (ConvertTo-BigEndian 0x0010 2) + (ConvertTo-BigEndian 0x0010 2) + (ConvertTo-BigEndian $Size 2) + (ConvertTo-BigEndian 0 4)
    } else {
        # TPM_ALG_ECC, the symmetric algorithm, the scheme, the curve and the key derivation function
        $Parameters = (ConvertTo-BigEndian 0x0023 2) + (ConvertTo-BigEndian 0x0010 2) + (ConvertTo-BigEndian 0x0010 2) + (ConvertTo-BigEndian $Size 2) + (ConvertTo-BigEndian 0x0010 2)
    }
    $Result = Invoke-TPMCommand -CommandCode 0x18A -Parameters $Parameters
    return ($null -ne $Result -and $Result.ResponseCode -eq 0)
}

function Test-ProviderKey {
    <#
    .SYNOPSIS
        Test whether the Microsoft Platform Crypto Provider can create a key of the type
    .DESCRIPTION
        The key is not saved, since it has no name, and it is discarded immediately.
    #>
    [OutputType([bool])]
    param(
        [Parameter(Mandatory=$true)][System.Security.Cryptography.CngAlgorithm]$Algorithm,
        [int]$Length = 0
    )
    $Parameters = New-Object System.Security.Cryptography.CngKeyCreationParameters
    $Parameters.Provider = New-Object System.Security.Cryptography.CngProvider $TPMKSP
    $Parameters.KeyUsage = [System.Security.Cryptography.CngKeyUsages]::Signing
    if ($Length -gt 0) {
        $LengthProperty = New-Object System.Security.Cryptography.CngProperty "Length", ([BitConverter]::GetBytes([int]$Length)), ([System.Security.Cryptography.CngPropertyOptions]::None)
        $Parameters.Parameters.Add($LengthProperty)
    }
    try {
        $Key = [System.Security.Cryptography.CngKey]::Create($Algorithm, $null, $Parameters)
        $Key.Dispose()
        return $true
    } catch {
        return $false
    }
}

function Format-Support {
    <#
    .SYNOPSIS
        Format a support flag for the table
    #>
    [OutputType([string])]
    param(
        [Parameter(Mandatory=$true)][bool]$Supported
    )
    if ($Supported) {
        return "yes"
    }
    return "no"
}

$Context = [IntPtr]::Zero
# The version of the parameters is 2, and the flag 4 includes TPM 2.0 devices.
$Status = [TPMTools.Tbs]::Tbsi_Context_Create([uint32[]](2, 4), [ref]$Context)
if ($Status -ne 0) {
    Show-Output ("Could not connect to the TPM: TBS error 0x{0:X8}. Is there a TPM 2.0 that is enabled?" -f $Status) -ForegroundColor Red
    exit 1
}
$script:TbsContext = $Context
try {
    $Family = Get-TPMProperty 0x100
    if ($Family -eq 0) {
        Show-Output "The TPM did not answer the capability query. A TPM 2.0 is required." -ForegroundColor Red
        exit 1
    }
    $Revision = Get-TPMProperty 0x102
    $FirmwareHigh = Get-TPMProperty 0x10B
    $FirmwareLow = Get-TPMProperty 0x10C
    Show-Output "TPM" -ForegroundColor Cyan
    Show-Output "  Manufacturer:     $(ConvertTo-AsciiText (Get-TPMProperty 0x105))"
    Show-Output "  Specification:    $(ConvertTo-AsciiText $Family), revision $([Math]::Floor($Revision / 100)).$($Revision % 100)"
    Show-Output ("  Firmware version: {0}.{1}.{2}.{3}" -f ($FirmwareHigh -shr 16), ($FirmwareHigh -band 0xFFFF), ($FirmwareLow -shr 16), ($FirmwareLow -band 0xFFFF))

    $AlgorithmData = Get-TPMCapability -Capability 0 -Property 0 -Count 256
    if ($null -ne $AlgorithmData) {
        $Count = Read-BigEndian $AlgorithmData 0 4
        $Present = @()
        for ($i = 0; $i -lt $Count; $i++) {
            $Id = [int](Read-BigEndian $AlgorithmData (4 + 6 * $i) 2)
            if ($AlgorithmNames.ContainsKey($Id)) {
                $Present += $AlgorithmNames[$Id]
            } else {
                $Present += ("0x{0:X4}" -f $Id)
            }
        }
        Show-Output ""
        Show-Output "Algorithms of the TPM" -ForegroundColor Cyan
        foreach ($Category in $AlgorithmCategories.Keys) {
            $InCategory = @($AlgorithmCategories[$Category] | Where-Object { $Present -contains $_ })
            if ($InCategory.Count -gt 0) {
                Show-Output ("  {0,-29} {1}" -f "${Category}:", ($InCategory -join ", "))
            }
        }
        $Known = @($AlgorithmCategories.Values | ForEach-Object { $_ })
        $Unknown = @($Present | Where-Object { $Known -notcontains $_ })
        if ($Unknown.Count -gt 0) {
            Show-Output ("  {0,-29} {1}" -f "Not in the lists above:", ($Unknown -join ", "))
        }
    }

    $CurveData = Get-TPMCapability -Capability 8 -Property 0 -Count 64
    if ($null -ne $CurveData) {
        $Count = Read-BigEndian $CurveData 0 4
        $Curves = @()
        for ($i = 0; $i -lt $Count; $i++) {
            $Id = [int](Read-BigEndian $CurveData (4 + 2 * $i) 2)
            if ($CurveNames.ContainsKey($Id)) {
                $Curves += $CurveNames[$Id]
            } else {
                $Curves += ("0x{0:X4}" -f $Id)
            }
        }
        Show-Output ""
        Show-Output "Elliptic curves of the TPM" -ForegroundColor Cyan
        Show-Output "  $($Curves -join ', ')"
    }

    $RsaLengths = @(1024, 2048, 3072, 4096 | Where-Object { Test-TPMParameter -Type RSA -Size $_ })
    Show-Output ""
    Show-Output "RSA key lengths accepted by the TPM (of 1024, 2048, 3072 and 4096 bits)" -ForegroundColor Cyan
    Show-Output "  $($RsaLengths -join ', ')"

    # The SSH key types of New-TPMSSHKey.ps1
    $SshTypes = @(
        @{ Name = "ECDSA P-256"; Tpm = (Test-TPMParameter -Type ECC -Size 3); Algorithm = [System.Security.Cryptography.CngAlgorithm]::ECDsaP256; Length = 0 }
        @{ Name = "ECDSA P-384"; Tpm = (Test-TPMParameter -Type ECC -Size 4); Algorithm = [System.Security.Cryptography.CngAlgorithm]::ECDsaP384; Length = 0 }
        @{ Name = "ECDSA P-521"; Tpm = (Test-TPMParameter -Type ECC -Size 5); Algorithm = [System.Security.Cryptography.CngAlgorithm]::ECDsaP521; Length = 0 }
        @{ Name = "RSA 2048"; Tpm = (Test-TPMParameter -Type RSA -Size 2048); Algorithm = [System.Security.Cryptography.CngAlgorithm]::Rsa; Length = 2048 }
        @{ Name = "RSA 3072"; Tpm = (Test-TPMParameter -Type RSA -Size 3072); Algorithm = [System.Security.Cryptography.CngAlgorithm]::Rsa; Length = 3072 }
        @{ Name = "RSA 4096"; Tpm = (Test-TPMParameter -Type RSA -Size 4096); Algorithm = [System.Security.Cryptography.CngAlgorithm]::Rsa; Length = 4096 }
    )
    Show-Output ""
    Show-Output "SSH key types" -ForegroundColor Cyan
    Show-Output ("  {0,-12} {1,-6} {2}" -f "Type", "TPM", "Windows provider (New-TPMSSHKey.ps1)")
    foreach ($Type in $SshTypes) {
        $ProviderSupport = Test-ProviderKey -Algorithm $Type.Algorithm -Length $Type.Length
        Show-Output ("  {0,-12} {1,-6} {2}" -f $Type.Name, (Format-Support $Type.Tpm), (Format-Support $ProviderSupport))
    }
    Show-Output ""
    Show-Output "GitHub accepts ECDSA keys and RSA keys of at least 3072 bits."
} finally {
    [void][TPMTools.Tbs]::Tbsip_Context_Close($Context)
}
