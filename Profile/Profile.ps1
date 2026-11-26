# This file gets loaded by both PowerShell and PowerShell ISE

# function Enable-SSHAgent {
#     . "${env:ProgramFiles}\Git\cmd\start-ssh-agent.cmd"
# }

# Import the Chocolatey Profile that contains the necessary code to enable
# tab-completions to function for `choco`.
# Be aware that if you are missing these lines from your profile, tab completion
# for `choco` will not function.
# See https://ch0.co/tab-completion for details.
$ChocolateyProfile = "${env:ChocolateyInstall}\helpers\chocolateyProfile.psm1"
if (Test-Path("${ChocolateyProfile}")) {
    Import-Module "${ChocolateyProfile}"
}

# The ssh-agent of Git for Windows uses MSYS sockets, which Microsoft OpenSSH in System32 cannot use.
# If System32\OpenSSH is before Git in PATH, "ssh-agent" would try to start the (usually disabled)
# Windows service and fail with error 1058, and "ssh-add" would not find the agent.
# Therefore the tools are explicitly aliased to the ones of Git for Windows, when available.
$GitSSHDir = "${env:ProgramFiles}\Git\usr\bin"
if (Test-Path -LiteralPath "${GitSSHDir}\ssh-agent.exe") {
    foreach ($SSHTool in @("ssh", "ssh-add", "ssh-agent")) {
        Set-Alias -Name $SSHTool -Value "${GitSSHDir}\${SSHTool}.exe" -Scope Global
    }
}

$SSHAgentStarted = $false
if (Get-Process | Where-Object {$_.Name -eq "ssh-agent"}) {} else {
    # OpenSSH 10.1 and later create the agent socket in ~/.ssh/agent/ by default.
    # The OpenSSH of Git for Windows cannot bind a socket through a junction, such as a symlinked ~/.ssh.
    # It fails with "Address already in use" and retries with new random names in an endless loop,
    # so "-T" is used to create the socket in /tmp as in the earlier versions.
    ssh-agent -s -T > "${Env:USERPROFILE}\.ssh-agent-info"
    $SSHAgentStarted = $true
}
if ($SSHAgentStarted -or (-not [Environment]::GetEnvironmentVariable("SSH_AUTH_SOCK", "User"))) {
    $SSHAgentInfo = Get-Content -Path "${Env:USERPROFILE}\.ssh-agent-info" -Raw
    if ($SSHAgentInfo -match "SSH_AUTH_SOCK=([^;]+);") {
        $Env:SSH_AUTH_SOCK = $Matches[1]
    }
    if ($SSHAgentInfo -match "SSH_AGENT_PID=(\d+);") {
        $Env:SSH_AGENT_PID = $Matches[1]
    } else {
        Write-Warning "Could not read the ssh-agent info from `"${Env:USERPROFILE}\.ssh-agent-info`". Stop the ssh-agent processes and open a new shell."
    }
}
if ($SSHAgentStarted) {
    & "${Env:USERPROFILE}\Git\private-scripts\ssh\Setup-Agent.ps1" | Out-Null
}

if ($env:ComputerName -eq "agx-z2e-win") {
    function Set-Monitors($Name) {
        $FilePath = "${PSScriptRoot}\DisplayConfig\${Name}.xml"
        if (Test-Path $FilePath) {
            Import-Module DisplayConfig
        } else {
            Write-Information "The monitor configuration was not found at `"${FilePath}`"".
        }
    }
}

# Aliases
Set-Alias htop pstop
