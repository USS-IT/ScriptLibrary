<#
	.SYNOPSIS
	Remotely enables Remote Desktop using WMI.
	
	.DESCRIPTION
	Remotely enables Remote Desktop for the target computer using WMI.
	
	.parameter ComputerName
	The name of the remote computer to enable Remote Desktop on.

	.NOTES
	Computer must be on the Hopkins network.
	Must be run from an account with local admin or Remote WMI Admin privileges on remote machine.
	Firewall must be set to allow WMI queries.
	
	Author: mcarras8
#>
param(
	[Parameter(Mandatory = $true)]
	[string]$ComputerName,

	[Parameter(Mandatory = $false)]
	[switch]$Force
)

$pingable = $false
If((Test-Connection -ComputerName $ComputerName -Count 1 -Quiet) -Or (Test-Connection -ComputerName $ComputerName -Count 1 -Quiet) -Or (Test-Connection -ComputerName $ComputerName -Count 1 -Quiet)) {
	Write-Host "[$ComputerName] appears to be online, querying..."
	$pingable = $true
} elseif ($Force) {
	Write-Warning "[$ComputerName] did not respond to any ping attempts, querying anyway..."
}
if ($pingable -or $Force) {
	$opt  = New-CimSessionOption -Protocol Dcom   # or omit for WinRM
	$sess = New-CimSession -ComputerName $ComputerName -SessionOption $opt   # add -Credential if needed

	try {
		$inst = Get-CimInstance -CimSession $sess `
			-Namespace root\CIMV2\TerminalServices `
			-ClassName Win32_TerminalServiceSetting

		[void]Invoke-CimMethod -InputObject $inst `
			-MethodName SetAllowTSConnections `
			-Arguments @{
				AllowTSConnections      = [uint32]1
				ModifyFirewallException = [uint32]1
			}
		
		Get-CimInstance -Namespace root\CIMV2\TerminalServices `
    	-ClassName Win32_TerminalServiceSetting -ComputerName $ComputerName |
    	Select-Object PSComputerName, AllowTSConnections
	}
	finally {
		Remove-CimSession $sess
	}

	
}
Read-Host "Press enter to exit" | Out-Null
