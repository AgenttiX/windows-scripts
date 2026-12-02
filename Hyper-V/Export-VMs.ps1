param(
    [Parameter(Mandatory=$true)] [string] $ExportPath,
    [string] $Server = "localhost"
)
Set-StrictMode -Version 3.0

Write-Output "Virtual machines on $Server"
Get-VM -ComputerName $Server

Write-Output "Replication status"
Get-VMReplication -ComputerName $Server

$vms = Get-VMReplication -ComputerName $Server -ReplicationMode Primary | Get-VM -Name {$_.VMName} | Where-Object {$_.State -eq "off" }
Write-Output "Virtual machines to be exported"
$vms

$vms | Export-VM -Path $ExportPath
