# Interactive network diagnostic tool for standard users
#
# - nslookup (with public DNS fallback)
# - ipconfig /flushdns
# - traceroute
#
# Author: Matt Carras (mcarras8)
# Created: 7-24-26

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ----------------------------
# Configuration
# ----------------------------

# Define selectable addresses in dropdown
$SelectableAddresses = @(
	"vpn.jh.edu",
    "jhu.edu",
    "johnshopkins.edu",
    "hopkinsmedicine.org",
	"login.jh.edu",
	"login.microsoftonline.com",
	"microsoft.com"
)

# Define additional public DNS to check DNS against.
$AddlPublicDNS = @(
	'8.8.8.8',
	'1.1.1.1'
)

# Title for the form and message boxes.
$UITitle = "IT Network Diagnostics"

$LogDir = "C:\USS\Logs\User\NetworkUtilities"
# -- END Configuration --

# Create the log path if it doesn't already exist
if (-not (Test-Path $LogDir -PathType Container)) {
	$null = New-Item -Path $LogDir -ItemType Directory
}
try {
	$_scriptName = Split-Path -Leaf $PSCommandPath
} catch {
	$_scriptName = "Show-NetDiagnosticTool.ps1"
}
$LogPath = "$LogDir\$($_scriptName).log"
Start-Transcript $LogPath -Force

# Use WScript popup instead of MessageBox static calls
$script:Popup = New-Object -ComObject WScript.Shell

# Row number -> controls in that row
$script:ControlRows = @{}

# Create the main script form.
$FormMain = New-Object System.Windows.Forms.Form

# Add domain to SelectableAddresses, if it exists
$JoinedDomain = (Get-CimInstance Win32_ComputerSystem | Select -ExpandProperty Domain)
if (-Not [string]::IsNullOrEmpty($JoinedDomain)) {
	$SelectableAddresses += $JoinedDomain
}

# ----------------------------
# Helper functions
# ----------------------------

function Add-FormControl {
	# Add a new control to our main form.
    param(
		[Parameter(Mandatory=$true, Position=0)]
        [System.Windows.Forms.Control]$Control,
		
		[Parameter(Mandatory=$true, Position=1)]
        [int]$Row
    )

    if (-not $script:ControlRows.ContainsKey($Row)) {
        $script:ControlRows[$Row] = New-Object System.Collections.ArrayList
    }

	[void]$script:ControlRows[$Row].Add($Control)
	[void]$script:FormMain.Controls.Add($Control)
}

function Get-ControlRelativeLocation {
	# Get the relative Location point for the given row for Windows Forms.
    param(
		[Parameter(Mandatory=$true, Position=0)]
        [int]$Row,
				
        [int]$Spacing = 10,
		
        [int]$MarginLeft = 10,
		
        [int]$MarginTop = 10
    )

	$X = $MarginLeft
	$Y = $MarginTop
    # First control on first row
    if (-not $script:ControlRows.ContainsKey($Row) -Or $script:ControlRows[$Row].Count -eq 0) {		
		if ($script:ControlRows.ContainsKey($Row - 1)) {
			$PreviousRow = $script:ControlRows[$Row - 1]
			if ($PreviousRow.Count -gt 0) {
				$TallestBottom = (
					$PreviousRow |
					ForEach-Object { $_.Bottom } |
					Measure-Object -Maximum
				).Maximum

				$Y = $TallestBottom + $Spacing
			}
		}
    } else {
		$LastControl =
			$script:ControlRows[$Row][
				$script:ControlRows[$Row].Count - 1
			]
			
		$X = $LastControl.Right + $Spacing
		$Y = $LastControl.Top
	}

    return New-Object System.Drawing.Point($X, $Y)
}

# Function to get the target address (either from dropdown or custom input)
function Get-TargetAddress {
    if ($script:comboBoxAddress.SelectedItem -eq "-- Custom Address --") {
        $customAddr = $script:textBoxCustom.Text.Trim()
        if ([string]::IsNullOrWhiteSpace($customAddr)) {
            [System.Windows.Forms.MessageBox]::Show(
                "Please enter a custom address (domain or IP).",
                "Input Required",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Warning
            )
            return $null
        }
        return $customAddr
    }
    else {
        return $script:comboBoxAddress.SelectedItem
    }
}

# Function to validate if input is an IP address
function Test-IsIPAddress {
    param ([string]$Address)
    
    return ($Address -as [IPAddress]) -ne $null
}

# Function to enable/disable buttons during job execution
function Set-ButtonState {
    param([bool]$Running)
    
    $script:buttonDNS.Enabled = -not $Running
    $script:buttonTraceroute.Enabled = -not $Running
	$script:buttonPing.Enabled = -not $Running
    $script:buttonFlushDNS.Enabled = -not $Running
    $script:buttonCancel.Enabled = $Running
    $script:buttonSaveLog.Enabled = -not $Running
    $script:comboBoxAddress.Enabled = -not $Running
    $script:textBoxCustom.Enabled = -not $Running
	$script:buttonAdapterInfo.Enabled = -not $Running
}

# -- END FUNCTIONS --

# -- START MAIN SCRIPT --

# Global variable to track running job and last operation
$script:currentJob = $null
$script:lastOperation = "DNS"  # Default operation type for filename

# Create the main form
$FormMain = New-Object System.Windows.Forms.Form
$FormMain.Text = $UITitle
$FormMain.Size = New-Object System.Drawing.Size(800, 600)
$FormMain.StartPosition = "CenterScreen"
$FormMain.FormBorderStyle = "FixedDialog"
$FormMain.MaximizeBox = $false

# Define margins and spacing
$marginLeft = 10
$marginTop = 10
$spacing = 10
$script:buttonHeight = 30
$labelHeight = 20
$script:buttonWidth = 120

# Named Colors
# https://learn.microsoft.com/en-us/dotnet/api/system.windows.media.colors?view=windowsdesktop-10.0

# Row 0
$row = 0
# Create address selection label
$labelSelectAddress = New-Object System.Windows.Forms.Label
$labelSelectAddress.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$labelSelectAddress.Size = New-Object System.Drawing.Size(150, $labelHeight)
$labelSelectAddress.Text = "Select Address to Check:"
Add-FormControl $labelSelectAddress $row

# Create address dropdown
$comboBoxAddress = New-Object System.Windows.Forms.ComboBox
$comboBoxAddress.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$comboBoxAddress.Size = New-Object System.Drawing.Size(200, $labelHeight)
$comboBoxAddress.DropDownStyle = "DropDownList"
foreach ($address in $SelectableAddresses) {
    $comboBoxAddress.Items.Add($address) | Out-Null
}
$comboBoxAddress.Items.Add("-- Custom Address --") | Out-Null
$comboBoxAddress.SelectedIndex = 0
Add-FormControl $comboBoxAddress $row

# Create custom address label
$labelCustom = New-Object System.Windows.Forms.Label
$labelCustom.Location = Get-ControlRelativeLocation -Row $row -Spacing 20 -MarginLeft $marginLeft -MarginTop $marginTop 
$labelCustom.Size = New-Object System.Drawing.Size(100, $labelHeight)
$labelCustom.Text = "Custom Address:"
$labelCustom.Visible = $false
Add-FormControl $labelCustom $row

# Create custom address textbox
$textBoxCustom = New-Object System.Windows.Forms.TextBox
$textBoxCustom.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$textBoxCustom.Size = New-Object System.Drawing.Size(($FormMain.ClientSize.Width - $labelCustom.Right - $spacing - $marginLeft), $labelHeight)
$textBoxCustom.Visible = $false
$textBoxCustom.Text = ""
Add-FormControl $textBoxCustom $row

# Row 1
$row++
# Create DNS Check button
$script:buttonDNS = New-Object System.Windows.Forms.Button
$script:buttonDNS.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonDNS.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonDNS.Text = "Check DNS Servers"
$script:buttonDNS.BackColor = [System.Drawing.Color]::LightBlue
Add-FormControl $script:buttonDNS $row

# Create Traceroute button
$script:buttonTraceroute = New-Object System.Windows.Forms.Button
$script:buttonTraceroute.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonTraceroute.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonTraceroute.Text = "Traceroute"
$script:buttonTraceroute.BackColor = [System.Drawing.Color]::LightGreen
Add-FormControl $script:buttonTraceroute $row

# Create TcpPing button
$script:buttonPing = New-Object System.Windows.Forms.Button
$script:buttonPing.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonPing.Text = "Ping"
$script:buttonPing.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonPing.BackColor = [System.Drawing.Color]::Gold
Add-FormControl $script:buttonPing $row

# Create Flush DNS button
$script:buttonFlushDNS = New-Object System.Windows.Forms.Button
$script:buttonFlushDNS.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonFlushDNS.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonFlushDNS.Text = "Flush DNS"
$script:buttonFlushDNS.BackColor = [System.Drawing.Color]::LightYellow
Add-FormControl $script:buttonFlushDNS $row

# Create Adapters button
$script:buttonAdapterInfo = New-Object System.Windows.Forms.Button
$script:buttonAdapterInfo.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonAdapterInfo.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonAdapterInfo.Text = "Adapter Info"
$script:buttonAdapterInfo.BackColor = [System.Drawing.Color]::LightPink
Add-FormControl $script:buttonAdapterInfo $row

# Row 3
$row++
# Create Save Log button 
$script:buttonSaveLog = New-Object System.Windows.Forms.Button
$script:buttonSaveLog.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonSaveLog.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonSaveLog.Text = "Save Log"
$script:buttonSaveLog.BackColor = [System.Drawing.Color]::LightCyan
Add-FormControl $script:buttonSaveLog $row

# Create Clear button 
$script:buttonClear = New-Object System.Windows.Forms.Button
$script:buttonClear.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonClear.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonClear.Text = "Clear Results"
$script:buttonClear.BackColor = [System.Drawing.Color]::LightCoral
Add-FormControl $script:buttonClear $row

# Create Cancel button 
$script:buttonCancel = New-Object System.Windows.Forms.Button
$script:buttonCancel.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$script:buttonCancel.Size = New-Object System.Drawing.Size($script:buttonWidth, $script:buttonHeight)
$script:buttonCancel.Text = "Cancel"
$script:buttonCancel.BackColor = [System.Drawing.Color]::Orange
$script:buttonCancel.Enabled = $false
Add-FormControl $script:buttonCancel $row

# Row 4
$row++
# Create results text box (fills remaining space)
$textBoxResults = New-Object System.Windows.Forms.TextBox
$textBoxResults.Location = Get-ControlRelativeLocation -Row $row -MarginLeft $marginLeft -MarginTop $marginTop -Spacing $spacing
$textBoxResults.Size = New-Object System.Drawing.Size(
    ($FormMain.ClientSize.Width - $textBoxResults.Location.X - (2 * $marginLeft)), 
	($FormMain.ClientSize.Height - $textBoxResults.Location.Y - $marginTop)
)
$textBoxResults.Multiline = $true
$textBoxResults.ScrollBars = "Vertical"
$textBoxResults.Font = New-Object System.Drawing.Font("Consolas", 9)
$textBoxResults.ReadOnly = $true
$textBoxResults.Anchor = [System.Windows.Forms.AnchorStyles]::Top -bor 
                         [System.Windows.Forms.AnchorStyles]::Bottom -bor 
                         [System.Windows.Forms.AnchorStyles]::Left -bor 
                         [System.Windows.Forms.AnchorStyles]::Right
Add-FormControl $textBoxResults $row

# Create a timer for updating job output
$timer = New-Object System.Windows.Forms.Timer
$timer.Interval = 250  # Update every 250ms

# Event handler for dropdown selection change
$comboBoxAddress.Add_SelectedIndexChanged({
    if ($comboBoxAddress.SelectedItem -eq "-- Custom Address --") {
        $labelCustom.Visible = $true
        $textBoxCustom.Visible = $true
        $textBoxCustom.Focus()
    }
    else {
        $labelCustom.Visible = $false
        $textBoxCustom.Visible = $false
    }
})

# Timer tick event to check job status and update output
$timer.Add_Tick({
    if ($script:currentJob -ne $null) {
        # Check if job is still running
        if ($script:currentJob.State -eq 'Running') {
            # Receive any new output
            $output = Receive-Job -Job $script:currentJob
            if ($output) {
                $textBoxResults.AppendText($output)
            }
        }
        else {
            # Job completed or stopped
            $output = Receive-Job -Job $script:currentJob
            if ($output) {
				# Strip NULs just in case
				$textBoxResults.AppendText((($output -join '') -replace "`0", ""))
			}
            
            if ($script:currentJob.State -eq 'Completed') {
                $textBoxResults.AppendText("`r`n" + "=" * 80 + "`r`n")
                $textBoxResults.AppendText("Operation completed at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`n")
            }
            elseif ($script:currentJob.State -eq 'Stopped') {
                $textBoxResults.AppendText("`r`n" + "=" * 80 + "`r`n")
                $textBoxResults.AppendText("Operation cancelled by user at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`n")
            }
            elseif ($script:currentJob.State -eq 'Failed') {
                $textBoxResults.AppendText("`r`n" + "=" * 80 + "`r`n")
                $textBoxResults.AppendText("Operation failed: $($script:currentJob.ChildJobs[0].JobStateInfo.Reason.Message)`r`n")
            }
            
            Remove-Job -Job $script:currentJob -Force
            $script:currentJob = $null
            $timer.Stop()
            Set-ButtonState -Running $false
            $FormMain.Cursor = [System.Windows.Forms.Cursors]::Default
        }
    }
})

# DNS Check button click event
$script:buttonDNS.Add_Click({
    $selectedTarget = Get-TargetAddress
    if ($null -eq $selectedTarget) {
        return
    }
    
    $script:lastOperation = "DNS"
    
    $textBoxResults.Clear()
    $textBoxResults.Text = "Checking DNS servers for $selectedTarget...`r`n"
    $textBoxResults.Text += "=" * 80 + "`r`n`r`n"
    
    Set-ButtonState -Running $true
    $FormMain.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    
    # Start DNS check as a background job
    $script:currentJob = Start-Job -ScriptBlock {
        param($target, $isIP, $AddlDNS)
        
        function Get-ActiveDNSServers {
			# Return a hashtable with activeAdapters and uniqueDNSServers.	
			param ()
			
			$results = @{
				"activeAdapters" = @()
				"uniqueDNSServers" = @()
			}
			
            $adapters = Get-NetAdapter | Where-Object { $_.Status -eq "Up" }
            
            foreach ($adapter in $adapters) {
                $dnsServers = Get-DnsClientServerAddress -InterfaceIndex $adapter.InterfaceIndex -AddressFamily IPv4 | 
                              Where-Object { $_.ServerAddresses.Count -gt 0 }
                
                if ($dnsServers -and $dnsServers.ServerAddresses) {
					$dnsServers = $dnsServers.ServerAddresses
                    $results.uniqueDNSServers += $dnsServers
                } else {
					$dnsServers = $null
				}
				$results.activeAdapters += [PSCustomObject]@{
					"Name" = $adapter.Name
					"InterfaceDescription" = $adapter.InterfaceDescription
					"dnsServers" = $dnsServers
				}
            }
			
			$results.uniqueDNSServers = $results.uniqueDNSServers | Select -Unique

            return $results
        }
        
        function Test-DNSResolution {
			# Return a string result of whether the resolution failed or not.
			
            param (
                [string]$Domain,
                [string]$DNSServer
            )
            
            try {
                $result = Resolve-DnsName -Name $Domain -Server $DNSServer -ErrorAction Stop
                $ipAddresses = $result | Where-Object { $_.Type -eq "A" -or $_.Type -eq "AAAA" } | Select-Object -ExpandProperty IPAddress
                if ($ipAddresses) {
                    return ($ipAddresses -join ", ")
                }
                else {
                    return "No A/AAAA records found"
                }
            }
            catch {
                return "FAILED: $($_.Exception.Message)"
            }
        }
        
        $dnsInfo = Get-ActiveDNSServers
		
        if (($dnsInfo.activeAdapters | Measure).Count -eq 0) {
            Write-Output "No active network adapters found.`r`n"
        } else {
			Write-Output ("-" * 80 + "`r`n")
			foreach ($adapter in $dnsInfo.activeAdapters) {
					Write-Output "`r`n"
                    Write-Output "Active Adapter: $($adapter.Name)`r`n"
                    Write-Output "Description: $($adapter.InterfaceDescription)`r`n"
					Write-Output "DNS Servers: $($adapter.dnsServers -join ', ')`r`n"
			}
			Write-Output ("-" * 80 + "`r`n")
			
			$dnsServers = $dnsInfo.uniqueDNSServers
			if (($dnsServers | Measure).Count -eq 0) {
				Write-Output "WARNING: No DNS servers found on active network adapters.`r`n"
			}
			if (($AddlDNS | Measure).Count -gt 0) {
				$dnsServers = ($dnsServers + $AddlDNS) | Select -Unique
			}
            if ($isIP) {
                Write-Output "NOTE: Input appears to be an IP address. Performing reverse DNS lookup...`r`n`r`n"

				foreach ($dnsServer in $dnsServers) {
					Write-Output "  DNS Server: $dnsServer`r`n"
					
					try {
						$ptrResult = Resolve-DnsName -Name $target -Server $dnsServer -Type PTR -ErrorAction Stop
						$hostname = $ptrResult | Select-Object -First 1 -ExpandProperty NameHost
						Write-Output "    Reverse Lookup: SUCCESS - Hostname: $hostname`r`n"
					}
					catch {
						Write-Output "    Reverse Lookup: FAILED - $($_.Exception.Message)`r`n"
					}
				}
            } else {	
				foreach ($dnsServer in $dnsServers) {
					Write-Output "  DNS Server: $dnsServer`r`n"
					
					$resolution = Test-DNSResolution -Domain $target -DNSServer $dnsServer
					
					if ($resolution -match "FAILED") {
						Write-Output "    Resolution: $resolution`r`n"
					}
					else {
						Write-Output "    Resolution: SUCCESS - IP(s): $resolution`r`n"
					}
				}
            }
        }
    } -ArgumentList $selectedTarget, (Test-IsIPAddress -Address $selectedTarget), $script:AddlPublicDNS
    
    $timer.Start()
})

# Traceroute button click event
$script:buttonTraceroute.Add_Click({
    $selectedTarget = Get-TargetAddress
    if ($null -eq $selectedTarget) {
        return
    }
    
    $script:lastOperation = "Tracert"
    
    $textBoxResults.Clear()
    $textBoxResults.Text = "Performing traceroute to $selectedTarget...`r`n"
    $textBoxResults.Text += "=" * 80 + "`r`n`r`n"
    
    Set-ButtonState -Running $true
    $FormMain.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    
    # Start traceroute as a background job
    $script:currentJob = Start-Job -ScriptBlock {
        param($target)
        
        Write-Output "Tracing route to $target...`r`n`r`n"
        
        # Create process start info
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = "tracert.exe"
        $psi.Arguments = $target
        $psi.UseShellExecute = $false
        $psi.RedirectStandardOutput = $true
        $psi.RedirectStandardError = $true
        $psi.CreateNoWindow = $true
        
        # Start the process
        $process = New-Object System.Diagnostics.Process
        $process.StartInfo = $psi
        $process.Start() | Out-Null
        
        # Read output line by line as it becomes available
        while (-not $process.StandardOutput.EndOfStream) {
            $line = $process.StandardOutput.ReadLine()
            Write-Output "$line`r`n"
        }
        
        # Wait for process to complete
        $process.WaitForExit()
        
        # Check for any errors
        if ($process.ExitCode -ne 0) {
            $errorOutput = $process.StandardError.ReadToEnd()
            if ($errorOutput) {
                Write-Output "`r`nError: $errorOutput`r`n"
            }
        }
        
        $process.Dispose()
        
    } -ArgumentList $selectedTarget
    
    $timer.Start()
})

# Traceroute button click event
$script:buttonPing.Add_Click({
    $selectedTarget = Get-TargetAddress
    if ($null -eq $selectedTarget) {
        return
    }
    
	# Add HTTPS port if no port is given
	if ($selectedTarget -notlike "*:*") {
		$selectedTarget = $selectedTarget + ":443"
	}
    $script:lastOperation = "Ping"
    
    $textBoxResults.Clear()
    $textBoxResults.Text = "Performing TCP Ping to $selectedTarget...`r`n"
    $textBoxResults.Text += "=" * 80 + "`r`n`r`n"
    
    Set-ButtonState -Running $true
    $FormMain.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
	
	    $script:currentJob = Start-Job -ScriptBlock {
        param($target, $count, $warmup, $timeoutMs, $intervalMs)

        # ---------- Shared statistics output ----------
        function Write-LatencyStatistics {
            param(
                [System.Collections.Generic.List[double]]$Samples,
                [int]$Sent,
                [int]$Lost,
                [string]$Header
            )

            $received = $Samples.Count
            $lossPct  = if ($Sent -gt 0) { ($Lost / $Sent) * 100 } else { 0 }

            Write-Output "`r`n$Header`r`n"
            Write-Output ("  Sent = {0}, Received = {1}, Lost = {2} ({3:N1}% loss)`r`n" -f `
                $Sent, $received, $Lost, $lossPct)

            if ($received -gt 0) {
                $stats = $Samples | Measure-Object -Minimum -Maximum -Average
                Write-Output ("  Minimum = {0:N2}ms, Maximum = {1:N2}ms, Average = {2:N2}ms`r`n" -f `
                    $stats.Minimum, $stats.Maximum, $stats.Average)

                if ($received -gt 1) {
                    $mean   = $stats.Average
                    $stdDev = [Math]::Sqrt(
                        ($Samples | ForEach-Object { [Math]::Pow($_ - $mean, 2) } |
                         Measure-Object -Sum).Sum / ($received - 1)
                    )
                    Write-Output ("  Std deviation = {0:N2}ms (jitter)`r`n" -f $stdDev)
                }
            }
        }

        # ---------- Translate a SocketError into something a user can act on ----------
        function Get-SocketDiagnosis {
            param([System.Net.Sockets.SocketError]$Code)

            switch ($Code) {
                'ConnectionRefused' {
                    "Actively refused (RST). The host is reachable and routable, but nothing is listening on this port - or the service is stopped." }
                'TimedOut' {
                    "No response. The SYN was silently discarded, which is the signature of a firewall or ACL filtering this port." }
                'HostUnreachable' {
                    "Host unreachable (ICMP type 3). A router on the path has no route to the destination." }
                'NetworkUnreachable' {
                    "Network unreachable. Check the local routing table and default gateway." }
                'HostNotFound' {
                    "Name resolution failed at connect time." }
                default {
                    "Socket error: $Code" }
            }
        }

        # ---------- Resolve once, so connect timings exclude DNS ----------
        $idx      = $target.LastIndexOf(':')
        $hostName = $target.Substring(0, $idx)
        $port     = [int]$target.Substring($idx + 1)

        try {
            $addr = [System.Net.Dns]::GetHostAddresses($hostName) |
                    Where-Object { $_.AddressFamily -eq 'InterNetwork' } |
                    Select-Object -First 1
            if (-not $addr) { throw "No IPv4 address returned" }
        }
        catch {
            Write-Output "Unable to resolve $($hostName): $($_.Exception.Message)`r`n"
            return
        }

        $ip = $addr.IPAddressToString
        Write-Output "TCP connect to $($ip):$port ($hostName):`r`n"
        Write-Output "$count iterations (warmup $warmup) connecting test:`r`n`r`n"

        # ---------- One TCP connect attempt ----------
        function Invoke-TcpConnect {
            param([System.Net.IPAddress]$Address, [int]$Port, [int]$TimeoutMs)

            $timedOut  = [System.Net.Sockets.SocketError]::TimedOut
            $genericErr = [System.Net.Sockets.SocketError]::SocketError

            $client = New-Object System.Net.Sockets.TcpClient
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            try {
                $task = $client.ConnectAsync($Address, $Port)

                # WaitOne signals on ANY completion and never throws, unlike
                # Task.Wait(), which raises AggregateException on a faulted task.
                $signaled = ([System.IAsyncResult]$task).AsyncWaitHandle.WaitOne($TimeoutMs)
                $sw.Stop()

                if (-not $signaled) {
                    # Still pending. Observe any later fault so it stays handled.
                    [void]$task.ContinueWith(
						[Action[System.Threading.Tasks.Task]]{
							param($t) $null = $t.Exception 
						}
					)
                    return [PSCustomObject]@{
                        Success = $false
						Ms = $null
						Code = $timedOut
						Local = $null
					}
                }

                if ($task.IsFaulted) {
                    # Reading .Exception marks it observed.
                    $base = $task.Exception.GetBaseException()
                    $code = if ($base -is [System.Net.Sockets.SocketException]) {
                                $base.SocketErrorCode
                            } else {
                                $genericErr
                            }
                    return [PSCustomObject]@{
                        Success = $false
						Ms = $null
						Code = $code
						Local = $null
					}
                }

                if ($task.IsCanceled) {
                    return [PSCustomObject]@{
                        Success = $false
						Ms = $null
						Code = $timedOut
						Local = $null
					}
                }

                return [PSCustomObject]@{
                    Success = $true
                    Ms      = $sw.Elapsed.TotalMilliseconds
                    Code    = [System.Net.Sockets.SocketError]::Success
                    Local   = $client.Client.LocalEndPoint.ToString()
                }
            }
            catch {
                # ConnectAsync itself can throw synchronously, e.g. on an
                # address-family mismatch before any packet is sent.
                $sw.Stop()
                $code = if ($_.Exception -is [System.Net.Sockets.SocketException]) {
                            $_.Exception.SocketErrorCode
                        } elseif ($_.Exception.InnerException -is [System.Net.Sockets.SocketException]) {
                            $_.Exception.InnerException.SocketErrorCode
                        } else {
                            $genericErr
                        }
                return [PSCustomObject]@{
                    Success = $false
					Ms = $null
					Code = $code
					Local = $null
				}
            }
            finally {
                $client.Close()
                $client.Dispose()
            }
        }

        # ---------- ICMP pass, used as a fallback ----------
        function Invoke-IcmpTest {
            param([System.Net.IPAddress]$Address, [int]$Count,
                  [int]$TimeoutMs, [int]$IntervalMs)

            Write-Output "`r`nFalling back to ICMP echo for $($Address.IPAddressToString):`r`n"
            Write-Output "NOTE: ICMP latency is NOT the same measurement as TCP connect time.`r`n"
            Write-Output "      It shows the path is alive; it does not test the service.`r`n`r`n"

            $ping    = New-Object System.Net.NetworkInformation.Ping
            $buffer  = [byte[]]@(0x61) * 32
            $options = New-Object System.Net.NetworkInformation.PingOptions(128, $false)

            $samples = New-Object System.Collections.Generic.List[double]
            $lost = 0

            try {
                for ($i = 1; $i -le $Count; $i++) {
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()
                    try {
                        $reply = $ping.Send($Address, $TimeoutMs, $buffer, $options)
                        $sw.Stop()

                        if ($reply.Status -eq 'Success') {
                            $ms = $sw.Elapsed.TotalMilliseconds
                            $samples.Add($ms)
                            Write-Output ("Reply from {0}: 32 bytes in {1:N2}ms TTL={2}`r`n" -f `
                                $reply.Address, $ms, $reply.Options.Ttl)
                        }
                        else {
                            $lost++
                            Write-Output ("Ping to {0}: {1}`r`n" -f `
                                $Address.IPAddressToString, $reply.Status)
                        }
                    }
                    catch {
                        $sw.Stop()
						$lost++
                        Write-Output ("Ping to {0}: {1}`r`n" -f `
                            $Address.IPAddressToString, $_.Exception.Message)
                    }

                    if ($i -lt $Count) { Start-Sleep -Milliseconds $IntervalMs }
                }
            }
            finally { $ping.Dispose() }

            Write-LatencyStatistics -Samples $samples -Sent $Count -Lost $lost `
                -Header "ICMP statistics for $($Address.IPAddressToString):"
        }

        # ---------- Warmup phase, with early bail-out ----------
        $warmupOk   = 0
        $lastCode   = $null

        for ($i = 1; $i -le $warmup; $i++) {
            $r = Invoke-TcpConnect -Address $addr -Port $port -TimeoutMs $timeoutMs
            if ($r.Success) {
                $warmupOk++
                Write-Output ("Connecting to {0}:{1} (warmup): from {2}: {3:N2}ms`r`n" -f `
                    $ip, $port, $r.Local, $r.Ms)
            }
            else {
                $lastCode = $r.Code
                Write-Output ("Connecting to {0}:{1} (warmup): {2}`r`n" -f $ip, $port, $r.Code)
            }
            Start-Sleep -Milliseconds $intervalMs
        }

        if ($warmup -gt 0 -and $warmupOk -eq 0) {
            Write-Output "`r`n" + ("-" * 60) + "`r`n"
            Write-Output "TCP port $port is not answering on $($ip).`r`n"
            Write-Output "Diagnosis: $(Get-SocketDiagnosis -Code $lastCode)`r`n"
            Write-Output ("-" * 60) + "`r`n"

            Invoke-IcmpTest -Address $addr -Count $count `
                -TimeoutMs $timeoutMs -IntervalMs $intervalMs
            return
        }

        # ---------- Measured phase ----------
        $samples = New-Object System.Collections.Generic.List[double]
        $lost = 0

        for ($i = 1; $i -le $count; $i++) {
            $r = Invoke-TcpConnect -Address $addr -Port $port -TimeoutMs $timeoutMs
            if ($r.Success) {
                $samples.Add($r.Ms)
                Write-Output ("Connecting to {0}:{1}: from {2}: {3:N2}ms`r`n" -f `
                    $ip, $port, $r.Local, $r.Ms)
            }
            else {
                $lost++
                Write-Output ("Connecting to {0}:{1}: {2}`r`n" -f $ip, $port, $r.Code)
            }
            if ($i -lt $count) { Start-Sleep -Milliseconds $intervalMs }
        }

        Write-LatencyStatistics -Samples $samples -Sent $count -Lost $lost `
            -Header "TCP connect statistics for $($ip):$($port):"

        # Intermittent TCP failures are worth an ICMP comparison.
        if ($lost -gt 0 -and $samples.Count -gt 0) {
            Write-Output "`r`nIntermittent TCP failures detected - comparing against ICMP.`r`n"
            Invoke-IcmpTest -Address $addr -Count ([Math]::Min($count, 10)) `
                -TimeoutMs $timeoutMs -IntervalMs $intervalMs
        }

    } -ArgumentList $selectedTarget, 20, 5, 5000, 1000
    
    $timer.Start()
})

# Flush DNS button click event
$script:buttonFlushDNS.Add_Click({
    $result = [System.Windows.Forms.MessageBox]::Show(
        "This will flush the DNS resolver cache. Continue?",
        "Flush DNS Cache",
        [System.Windows.Forms.MessageBoxButtons]::YesNo,
        [System.Windows.Forms.MessageBoxIcon]::Question
    )
    
    if ($result -eq [System.Windows.Forms.DialogResult]::Yes) {
        $textBoxResults.Clear()
        $textBoxResults.Text = "Flushing DNS cache...`r`n"
        $textBoxResults.Text += "=" * 80 + "`r`n`r`n"
        
        try {
            # Run ipconfig /flushdns
            $output = & ipconfig /flushdns 2>&1
            $textBoxResults.AppendText($output -join "`r`n")
            $textBoxResults.AppendText("`r`n`r`n")
            $textBoxResults.AppendText("=" * 80 + "`r`n")
            $textBoxResults.AppendText("DNS cache flushed successfully at $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')`r`n")
            
            [System.Windows.Forms.MessageBox]::Show(
                "DNS cache has been flushed successfully.",
                "Success",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        }
        catch {
            $textBoxResults.AppendText("ERROR: $($_.Exception.Message)`r`n")
            
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to flush DNS cache. Error: $($_.Exception.Message)",
                "Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
        }
    }
})

# Adapters button click event
$script:buttonAdapterInfo.Add_Click({
	$script:lastOperation = "Adapters"
    
	$FormMain.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
	Set-ButtonState -Running $true
	
    $textBoxResults.Clear()
    $textBoxResults.Text = "Getting network adapter info...`r`n"
	
	$script:currentJob = Start-Job -ScriptBlock {
		$adapters = Get-NetAdapter | Select *,@{N="IsUp"; Expression = { if ($_.Status -eq 'Up') { 1 } else { 0 } } } | Sort -Property 'IsUp' -Descending
		foreach ($adapter in $adapters) {
			if ($adapter.InterfaceIndex -ne $null) {
				$config = Get-NetIPConfiguration -InterfaceIndex $adapter.InterfaceIndex -Detailed
			}
			Write-Output "`r`n"
			Write-Output ("=" * 60 + "`r`n")
			Write-Output "Adapter: $($adapter.Name)`r`n"
			Write-Output "NetProfile.Name: $($config.NetProfile.Name)`r`n"
			Write-Output "Description: $($adapter.InterfaceDescription)`r`n"
			Write-Output "Status: $($adapter.Status)`r`n"
			Write-Output ("=" * 60 + "`r`n")
			Write-Output "MAC Address: $($adapter.MacAddress)`r`n"
			Write-Output "Link Speed: $($adapter.LinkSpeed)`r`n"
			Write-Output "Virtual: $($adapter.Virtual)`r`n"
			Write-Output "InterfaceIndex: $($adapter.InterfaceIndex)`r`n"
			Write-Output "Driver Information: $($adapter.DriverInformation)`r`n"
			Write-Output "Driver FileName: $($adapter.DriverFileName)`r`n"
			
			if ($config) {
				Write-Output "`r`n"
				Write-Output "IPv4 Address: $($config.IPv4Address.IPAddress)`r`n"
				Write-Output "IPv4 Default Gateway: $($config.IPv4DefaultGateway.NextHop)`r`n"
				$dnsServers = ($config.DNSServer | where {$_.AddressFamily -eq 2} | Select -ExpandProperty ServerAddresses) -join ', '
				Write-Output "IPv4 DNS Servers: $($dnsServers)`r`n"
				Write-Output "NetProfile.IPv4Connectivity: $($config.NetProfile.IPv4Connectivity)`r`n"
				Write-Output "NetIPv4Interface.DHCP: $($config.NetIPv4Interface.DHCP)`r`n"
				Write-Output "IPv4 Default Gateway Destination Prefix: $($config.IPv4DefaultGateway.DestinationPrefix)`r`n"
				Write-Output "IPv4 Default Gateway Route Metric: $($config.IPv4DefaultGateway.RouteMetric)`r`n"
				Write-Output "IPv4 Default Gateway Interface Metric: $($config.IPv4DefaultGateway.InterfaceMetric)`r`n"
				Write-Output "`r`n"
				Write-Output "IPv6 Address: $($config.IPv6Address.IPAddress)`r`n"
				Write-Output "IPv6 Default Gateway: $($config.IPv6DefaultGateway.NextHop)`r`n"
				$dnsServers = ($config.DNSServer | where {$_.AddressFamily -eq 23} | Select -ExpandProperty ServerAddresses) -join ', '
				Write-Output "IPv6 DNS Servers: $($dnsServers)`r`n"
				Write-Output "NetProfile.IPv6Connectivity: $($config.NetProfile.IPv6Connectivity)`r`n"
				Write-Output "NetIPv6Interface.DHCP: $($config.NetIPv6Interface.DHCP)`r`n"
				Write-Output "IPv6 Default Gateway Destination Prefix: $($config.IPv6DefaultGateway.DestinationPrefix)`r`n"
				Write-Output "IPv6 Default Gateway RouteMetric: $($config.IPv6DefaultGateway.RouteMetric)`r`n"
				Write-Output "IPv6 Default Gateway InterfaceMetric: $($config.IPv6DefaultGateway.InterfaceMetric)`r`n"
			}
		}
	}
	
	$timer.Start()
})

# Save Log button click event
$script:buttonSaveLog.Add_Click({
    if ([string]::IsNullOrWhiteSpace($textBoxResults.Text)) {
        [System.Windows.Forms.MessageBox]::Show(
            "No log data to save. Please run a diagnostic operation first.",
            "No Data",
            [System.Windows.Forms.MessageBoxButtons]::OK,
            [System.Windows.Forms.MessageBoxIcon]::Warning
        )
        return
    }
    
    # Create SaveFileDialog
    $saveFileDialog = New-Object System.Windows.Forms.SaveFileDialog
    
    # Generate default filename based on last operation
    $timestamp = Get-Date -Format "yyyyMMdd_HHmmss"
    $defaultFileName = "NetDiagnostics_$($script:lastOperation)_$timestamp.txt"
    
    # Set dialog properties
    $saveFileDialog.FileName = $defaultFileName
    $saveFileDialog.InitialDirectory = [Environment]::GetFolderPath("Desktop")
    $saveFileDialog.Filter = "Text Files (*.txt)|*.txt|All Files (*.*)|*.*"
    $saveFileDialog.Title = "Save Network Diagnostics Log"
    $saveFileDialog.DefaultExt = "txt"
    
    # Show dialog and save if user clicks OK
    $result = $saveFileDialog.ShowDialog()
    
    if ($result -eq [System.Windows.Forms.DialogResult]::OK) {
        try {
            # Save the content to file
            $textBoxResults.Text | Out-File -FilePath $saveFileDialog.FileName -Encoding UTF8
            
            [System.Windows.Forms.MessageBox]::Show(
                "Log saved successfully to:`r`n$($saveFileDialog.FileName)",
                "Save Successful",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Information
            )
        }
        catch {
            [System.Windows.Forms.MessageBox]::Show(
                "Failed to save log file. Error: $($_.Exception.Message)",
                "Save Error",
                [System.Windows.Forms.MessageBoxButtons]::OK,
                [System.Windows.Forms.MessageBoxIcon]::Error
            )
        }
    }
})

# Cancel button click event
$script:buttonCancel.Add_Click({
    if ($script:currentJob -ne $null) {
        Stop-Job -Job $script:currentJob
        $textBoxResults.AppendText("`r`n[Cancelling operation...]`r`n")
    }
})

# Clear button click event
$script:buttonClear.Add_Click({
    $textBoxResults.Clear()
})

# Handle Ctrl+C in the form
$FormMain.Add_KeyDown({
    if ($_.Control -and $_.KeyCode -eq 'C') {
        if ($script:currentJob -ne $null) {
            Stop-Job -Job $script:currentJob
            $textBoxResults.AppendText("`r`n[Operation cancelled with Ctrl+C]`r`n")
        }
    }
})

# Cleanup on form close
$FormMain.Add_FormClosing({
    if ($script:currentJob -ne $null) {
        Stop-Job -Job $script:currentJob
        Remove-Job -Job $script:currentJob -Force
    }
    $timer.Stop()
    $timer.Dispose()
	
	try {
		Stop-Transcript | Out-Null
	} catch {}
})

# Show the form
[void]$FormMain.ShowDialog()

try {
	Stop-Transcript | Out-Null
} catch {}