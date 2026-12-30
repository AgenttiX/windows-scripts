"""Tests for Security/Enable-PostQuantum.ps1."""

from pathlib import Path
import shutil
import subprocess

import pytest

SCRIPT = Path(__file__).parent.parent / "Security" / "Enable-PostQuantum.ps1"

# Loads only the function to be tested, since running the script would change the system configuration.
COMMAND = """
$Ast = [System.Management.Automation.Language.Parser]::ParseFile('{script}', [ref]$null, [ref]$null)
$Function = $Ast.Find({{ $args[0].Name -eq 'Test-PostQuantumTlsSupport' }}, $true)
. ([scriptblock]::Create($Function.Extent.Text))
Test-PostQuantumTlsSupport -Version '{version}' -IsServer ${is_server}
"""


@pytest.mark.parametrize("shell", ["pwsh", "powershell"])
@pytest.mark.parametrize(
    ("version", "is_server", "supported"),
    [
        ("10.0.22631.9999", False, False),
        ("10.0.26100.8523", False, False),
        ("10.0.26100.8524", False, True),
        ("10.0.26200.8523", False, False),
        ("10.0.26200.8524", False, True),
        ("10.0.28000.2339", False, False),
        ("10.0.28000.2340", False, True),
        ("10.0.29000.1", False, True),
        ("10.0.20348.9999", True, False),
        ("10.0.26100.33157", True, False),
        ("10.0.26100.33158", True, True),
    ],
)
def test_post_quantum_tls_support(shell: str, version: str, is_server: bool, supported: bool) -> None:
    """The support should be detected based on the Windows build."""
    executable = shutil.which(shell)
    if executable is None:
        pytest.skip(f"{shell} is not installed")
    command = COMMAND.format(script=SCRIPT, version=version, is_server=is_server)
    result = subprocess.run(
        [executable, "-NoProfile", "-NonInteractive", "-Command", command],
        capture_output=True,
        check=True,
        text=True,
    )
    assert result.stdout.strip() == str(supported)
