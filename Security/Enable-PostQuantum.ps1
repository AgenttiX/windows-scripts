<#
.SYNOPSIS
    Enable the hybrid post-quantum key exchange secp384r1_mlkem1024 for TLS in Windows.
.DESCRIPTION
    Adds secp384r1_mlkem1024 as the first item of the TLS supported groups (previously "ECC curves") of Schannel.
    The other groups stay enabled, so connections to peers without post-quantum support keep working.
    The computer has to be rebooted for the change to take effect.

    Requires Windows 11 24H2 or Windows Server 2025 or later, with the updates
    - Windows 11 24H2 and 25H2: KB5089573 (build 26100.8524 or 26200.8524)
    - Windows 11 26H1: KB5095091 (build 28000.2340)
    - Windows Server 2025: KB5099536 (build 26100.33158)

    Limitations:
    - The group is used only with TLS 1.3, and only if the other side also supports it.
    - This affects only programs that use Schannel. For example Firefox and Chromium-based browsers
      have their own TLS implementations.
    - The group is not available if the legacy FIPS mode is enabled.
    - The group policy "ECC Curve Order" overrides this setting. If it's in use, add the group there instead.

    To undo the change, run this as an administrator and reboot:
    Disable-TlsEccCurve -Name "secp384r1_mlkem1024"
.PARAMETER Elevated
    This parameter is for internal use to check whether an UAC prompt has already been attempted.
.EXAMPLE
    .\Enable-PostQuantum.ps1
.LINK
    https://learn.microsoft.com/en-us/windows-server/security/tls/manage-tls
.LINK
    https://learn.microsoft.com/en-us/windows/win32/secauthn/tls-supported-groups-in-windows-11-24h2-and-later
.LINK
    https://learn.microsoft.com/en-us/powershell/module/tls/enable-tlsecccurve
.LINK
    https://techcommunity.microsoft.com/blog/post-quantum-crypto-tech-blog/windows-tls-1-3-and-post-quantum-crypto-faq/4556389
#>

[Diagnostics.CodeAnalysis.SuppressMessageAttribute("PSReviewUnusedParameter", "Elevated", Justification="Used in utils")]
param(
    [switch]$Elevated
)

Set-StrictMode -Version 3.0
$ErrorActionPreference = "Stop"
. "${PSScriptRoot}\..\Utils.ps1"

$GroupName = "secp384r1_mlkem1024"

function Get-TlsGroup {
    <#
    .SYNOPSIS
        Get the names of the enabled TLS supported groups in the order of priority.
    #>
    [OutputType([string[]])]
    param()
    # Get-TlsEccCurve returns the list as a single object, so it has to be unrolled.
    return Get-TlsEccCurve | ForEach-Object { $_ }
}

function Test-PostQuantumTlsSupport {
    <#
    .SYNOPSIS
        Test whether the given Windows version supports hybrid post-quantum key exchange in TLS.
    #>
    [OutputType([bool])]
    param(
        [Parameter(Mandatory=$true)][version]$Version,
        [Parameter(Mandatory=$true)][bool]$IsServer
    )
    if ($IsServer) {
        return $Version -ge [version]"10.0.26100.33158"
    }
    # Each Windows 11 release has its own update revisions.
    switch ($Version.Build) {
        26100 { return $Version.Revision -ge 8524 }
        26200 { return $Version.Revision -ge 8524 }
        28000 { return $Version.Revision -ge 2340 }
    }
    return $Version.Build -gt 28000
}

# Enable-TlsEccCurve accepts any name without an error, so the support has to be checked separately.
$WindowsInfo = Get-ItemProperty -Path "HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion"
$WindowsVersion = [version]"10.0.$($WindowsInfo.CurrentBuild).$($WindowsInfo.UBR)"
if (-not (Test-PostQuantumTlsSupport -Version $WindowsVersion -IsServer (Get-IsServer))) {
    Show-Output -ForegroundColor Red "This Windows version (${WindowsVersion}) does not support ${GroupName}. Please install the latest Windows updates."
    exit 1
}

$Policy = Get-ItemProperty `
    -Path "HKLM:\SOFTWARE\Policies\Microsoft\Cryptography\Configuration\SSL\00010002" `
    -Name "EccCurves" `
    -ErrorAction SilentlyContinue
if ($Policy) {
    if ($Policy.EccCurves -contains $GroupName) {
        Show-Output -ForegroundColor Green "${GroupName} is already enabled by group policy."
        exit 0
    }
    Show-Output -ForegroundColor Red "The TLS groups are configured by group policy, which overrides the local setting."
    Show-Output "Please add ${GroupName} as the first line of this policy instead:"
    Show-Output "Computer Configuration > Administrative Templates > Network > SSL Configuration Settings > ECC Curve Order"
    exit 1
}

if (@(Get-TlsGroup)[0] -eq $GroupName) {
    Show-Output -ForegroundColor Green "${GroupName} is already enabled. If you have not rebooted since enabling it, please reboot."
    exit 0
}

Elevate($myinvocation.MyCommand.Definition)

Show-Output -ForegroundColor Cyan "Enabling ${GroupName} for TLS"
Enable-TlsEccCurve -Name $GroupName -Position 0

$Groups = @(Get-TlsGroup)
Show-Output "TLS groups in the order of priority: $($Groups -join ', ')"
if ($Groups[0] -ne $GroupName) {
    Show-Output -ForegroundColor Red "Enabling ${GroupName} as the first group failed."
    exit 1
}
Show-Output -ForegroundColor Green "${GroupName} is now enabled. Please reboot the computer for the change to take effect."
