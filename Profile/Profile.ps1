# This file gets loaded by both PowerShell and PowerShell ISE

# function Enable-SSHAgent {
#     . "${env:ProgramFiles}\Git\cmd\start-ssh-agent.cmd"
# }

# The cmdlets of Microsoft.PowerShell.Management (Test-Path, Get-Process, Get-Content etc.) and
# Microsoft.PowerShell.Utility (Set-Alias etc.) are avoided in this file, since loading the modules
# delays the first prompt. .NET methods and the alias provider are used instead.

# The Chocolatey Profile contains the code that enables tab-completion for `choco` and the `refreshenv` command.
# See https://ch0.co/tab-completion for details.
# Its default import takes several seconds on computers that scan or log script files, since it loads
# two large signed scripts. Therefore the import is deferred until the first tab-completion of `choco`
# or the first call of `refreshenv`.
$ChocolateyProfile = "${env:ChocolateyInstall}\helpers\chocolateyProfile.psm1"
if ([IO.File]::Exists($ChocolateyProfile)) {
    # The module registers its own completer for `choco`, which replaces this one on import.
    Register-ArgumentCompleter -Native -CommandName "choco" -ScriptBlock {
        param($wordToComplete, $commandAst, $cursorColumn)
        # The first parameter is required by the completer signature, but unused.
        $null = $wordToComplete
        Import-Module "${ChocolateyProfile}" -Global
        # The command line is built as in the completer of the Chocolatey Profile.
        $OwnCommandLine = [string] $commandAst
        $OwnCommandLine = $OwnCommandLine.Substring(0, [Math]::Min($OwnCommandLine.Length, $cursorColumn))
        $OwnCommandLine += " " * ($cursorColumn - $OwnCommandLine.Length)
        # ChocolateyTabExpansion is not exported from the module, so it is called in the module scope.
        & (Get-Module -Name "chocolateyProfile") { param($CommandLine) ChocolateyTabExpansion $CommandLine } $OwnCommandLine
    }
    # After the import, the alias of the module takes precedence over this function.
    function refreshenv {
        Import-Module "${ChocolateyProfile}" -Global
        Update-SessionEnvironment
    }
}

# The ssh-agent of Git for Windows uses MSYS sockets, which Microsoft OpenSSH in System32 cannot use.
# If System32\OpenSSH is before Git in PATH, "ssh-agent" would try to start the (usually disabled)
# Windows service and fail with error 1058, and "ssh-add" would not find the agent.
# Therefore the tools are explicitly aliased to the ones of Git for Windows, when available.
$GitSSHDir = "${env:ProgramFiles}\Git\usr\bin"
if ([IO.File]::Exists("${GitSSHDir}\ssh-agent.exe")) {
    foreach ($SSHTool in @("ssh", "ssh-add", "ssh-agent")) {
        # Setting the aliases through the provider avoids loading Microsoft.PowerShell.Utility for Set-Alias.
        # The profile is run in the global scope, so the aliases are global as with "Set-Alias -Scope Global".
        $null = $ExecutionContext.SessionState.InvokeProvider.Item.Set("alias:\${SSHTool}", "${GitSSHDir}\${SSHTool}.exe")
    }
}

$SSHAgentStarted = $false
$SSHAgentProcesses = [Diagnostics.Process]::GetProcessesByName("ssh-agent")
$SSHAgentRunning = $SSHAgentProcesses.Count -gt 0
foreach ($SSHAgentProcess in $SSHAgentProcesses) {
    $SSHAgentProcess.Dispose()
}
if (-not $SSHAgentRunning) {
    # OpenSSH 10.1 and later create the agent socket in ~/.ssh/agent/ by default.
    # The OpenSSH of Git for Windows cannot bind a socket through a junction, such as a symlinked ~/.ssh.
    # It fails with "Address already in use" and retries with new random names in an endless loop,
    # so "-T" is used to create the socket in /tmp as in the earlier versions.
    # The command name is in a variable to use the ssh-agent alias set above, or the one in PATH if there is no alias.
    $SSHAgentCommand = "ssh-agent"
    & $SSHAgentCommand -s -T > "${Env:USERPROFILE}\.ssh-agent-info"
    $SSHAgentStarted = $true
}
if ($SSHAgentStarted -or (-not [Environment]::GetEnvironmentVariable("SSH_AUTH_SOCK", "User"))) {
    $SSHAgentInfo = [IO.File]::ReadAllText("${Env:USERPROFILE}\.ssh-agent-info")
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

# Aliases (set through the provider as above)
$null = $ExecutionContext.SessionState.InvokeProvider.Item.Set('alias:\htop', 'pstop')
