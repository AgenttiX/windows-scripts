Set-StrictMode -Version 3.0
$ErrorActionPreference = "Stop"

. "$(Join-Path $((Get-Item "${PSScriptRoot}").Parent.FullName) "Utils.ps1")"

Show-Output "Configuring PowerShell profile."

# PowerShell 7 and Windows PowerShell 5.1 use different profile directories in Documents.
# $profile only points to the one of the running version, so both are configured explicitly.
$DocumentsDir = [Environment]::GetFolderPath("MyDocuments")
foreach ($ProfileDirName in @("PowerShell", "WindowsPowerShell")) {
    $ProfileDir = Join-Path "${DocumentsDir}" "${ProfileDirName}"
    $CreateNew = $true
    if (Test-Path -Path "${ProfileDir}") {
        $Item = Get-Item -Path "${ProfileDir}" -Force
        if ($Item.LinkType -eq "Junction" -and (@($Item.Target) -contains "${PSScriptRoot}")) {
            Show-Output "The junction ${ProfileDir} already exists."
            $CreateNew = $false
        } elseif ($Item.LinkType -eq "Junction") {
            Show-Output "Replacing the junction ${ProfileDir}, which points elsewhere."
            # Remove only the junction, not its target
            $Item.Delete()
        } else {
            Show-Output "Moving the existing ${ProfileDir} to ${ProfileDir}-old."
            Move-Item -Path "${ProfileDir}" -Destination "${ProfileDir}-old"
        }
    }
    if ($CreateNew) {
        New-Item -ItemType "Junction" -Path "${ProfileDir}" -Target "${PSScriptRoot}" | Out-Null
    }
}

Show-Output "PowerShell profile configuration is ready."
