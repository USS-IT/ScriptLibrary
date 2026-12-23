<#
	.SYNOPSIS
	Displays task sequence errors from the main SMSTS logfile and other warnings.
	
	.DESCRIPTION
	Displays task sequence errors from the main SMSTS logfile and other warnings, sends an email notification, and logs the results.
	
	.PARAMETER NotificationLogPath
	Path to the local log file to store the notifications. Defaults to OSDFailure_Notifications.log in _SMSTSLogPath.
	
  	.PARAMETER PopupTimeout
	Timeout on the pop-up shown at the end if any errors are detected. Default is 0 (never expire). 

	.PARAMETER PopupNonFatalTimeout
	Timeout on the pop-up shown at the end if any errors are detected but the task sequence did not fail. Default is 3600 (1 hour).

	.PARAMETER DisablePopup
	Don't show a pop-up message when errors are detected.
	
	.PARAMETER DisableEmail
	Don't email the results to the email address if it's set.
	
	.PARAMETER EmailSender
	Override the default email sender of ussitservices@jhu.edu.
	
	.PARAMETER EmailSmtp
	Override the default email server of smtp.johnshopkins.edu.
	
	.PARAMETER Domain
	Expected joined domain. Defaults to win.ad.jhu.edu.

  	.NOTES
	Author: Matt Carras (mcarras8)
	
	--Custom configurable TS Variables used--
	Email notifications: XOSDNotifyEmail or XOSDNotifyEmailChoice (in that order)
#>
param(
  [Parameter(Mandatory=$false)]
	[string]$NotificationLogPath="OSDTS_Notifications.log",
	
  [Parameter(Mandatory=$false)]
	[int]$PopupTimeout=0,

	[Parameter(Mandatory=$false)]
	[int]$PopupNonFatalTimeout=3600,

	[Parameter(Mandatory=$false)]
	[switch]$DisablePopup,

	[Parameter(Mandatory=$false)]
	[switch]$DisableEmail,
	
	[Parameter(Mandatory=$false)]
	[string]$EmailSender='USS IT Services <ussitservices@jhu.edu>',
	
	[Parameter(Mandatory=$false)]
	[string]$EmailSmtp='smtp.johnshopkins.edu',

  	[Parameter(Mandatory=$false)]
	[string]$Domain = 'win.ad.jhu.edu'
)

# -- FUNCTIONS START --
<#
	.SYNOPSIS
	Tests internet connectivity using Microsoft Connect Test.

	.DESCRIPTION
	Tests internet connectivity using Microsoft Connect Test, retrying up to a specified number of times.

	.PARAMETER Attempts
	The number of times to attempt the connection.

	.PARAMETER DelaySeconds
	The number of seconds to wait between attempts.
#>
function Test-InternetAccess {
   param(
        [int]$Attempts = 3,
        [int]$DelaySeconds = 5
    )

    for ($i = 0; $i -lt $Attempts; $i++) {
        try {
            $r = Invoke-WebRequest -Uri 'http://www.msftconnecttest.com/connecttest.txt' `
                     -UseBasicParsing -TimeoutSec 10 -MaximumRedirection 0 -ErrorAction Stop
            if ($r.StatusCode -eq 200 -and $r.Content.Trim() -eq 'Microsoft Connect Test') {
               return $true
            }
         }
         catch {
            # redirect (treated as error with MaxRedirection 0), timeout, DNS failure, etc.
         }
        Start-Sleep -Seconds $DelaySeconds
    }
    
    return $false
}
# -- FUNCTIONS END --

if ($NotificationLogPath -notlike '*\*') {
	$_notificationLogPath = "${logpath}\${NotificationLogPath}"
} else {
	$_notificationLogPath = $NotificationLogPath
}
Start-Transcript -Path $_notificationLogPath -Force

try {
	$tsenv = New-Object -ComObject Microsoft.SMS.TSEnvironment
	$logpath = $tsenv.Value("_SMSTSLogPath")
	$logfile = $logpath + "\smsts.log"
} catch {
	Write-Error $_
	Stop-Transcript | Out-Null
	[System.Environment]::Exit(-1)
}

# Check logfile for errors.
$errmsgs = @()
$errorCount = 0
Select-String -Path $logfile "<\!\[LOG\[(Failed to run the action:[^\]]+)]" -AllMatches | Foreach-Object {$_.Matches} | Foreach-Object {
	if ($_.Groups.Count -gt 1) {
		$errmsgs += @("* " + $_.Groups[1].Value)
		$errorCount++
	}
}

# Check for internet connectivity.
if (-Not (Test-InternetAccess)) {
	$errmsgs += @("* MS Connect Test failed. System may be missing MAC registration.")
	$errorCount++
}

$xosdcompleted = $tsenv.Value("XOSDCompleted")
$osdstatus = $tsenv.Value("OSDStatus")
$_smstsinwinpe = $tsenv.Value("_SMSTSInWinPE")
$xosdruntimestart = $tsenv.Value("XOSDRuntimeStart")
$systemName = $tsenv.Value("XFinalComputerName")

$xosdrenamesuccess = $tsenv.Value("XOSDRenameSuccess")
$xosdmovesuccess = $tsenv.Value("XOSDMoveSuccess")
$XHasTSOSDGUIRun = $tsenv.Value("XHasTSOSDGUIRun")
$XHasTSPartRun = $tsenv.Value("XHasTSPartRun")
$XHasTSNetRun = $tsenv.Value("XHasTSNetRun")
$XHasTSSoftwareRun = $tsenv.Value("XHasTSSoftwareRun")
$XHasTSPostSetupRun = $tsenv.Value("XHasTSPostSetupRun")
$XHasTSOSDGUICompleted = $tsenv.Value("XHasTSOSDGUICompleted")
$XHasTSPartCompleted = $tsenv.Value("XHasTSPartCompleted")
$XHasTSNetCompleted = $tsenv.Value("XHasTSNetCompleted")
$XHasTSSoftwareCompleted = $tsenv.Value("XHasTSSoftwareCompleted")
$XHasTSPostSetupCompleted = $tsenv.Value("XHasTSPostSetupCompleted")
$XHasTSPostSetupCompleted = $tsenv.Value("XHasTSPostSetupCompleted")
$XInstallSoftwareUpdates = $tsenv.Value("XInstallSoftwareUpdates")
$XTBDCustomDrivers = $tsenv.Value("XTBDCustomDrivers")

# Get the current runtime in hours.
# We use a WebRequest to avoid time syncing issues.
try {
	$xosdruntimestart = $xosdruntimestart -as [DateTime]
	if ($xosdruntimestart -is [DateTime]) {
		$internetDate = (Invoke-WebRequest -UseBasicParsing -Uri "http://johnshopkins.edu" -Method Head -TimeoutSec 120).Headers.Date -as [DateTime]
		if ($internetDate -is [DateTime]) {
			$runTimeHours = [math]::Round(($internetDate - $xosdruntimestart).TotalHours, 2)
		}
	}
} catch {
	Write-Error $_
}

# Show an error if computer isn't domain joined.
try {
	$cs = Get-CimInstance Win32_ComputerSystem
	if ($_smstsinwinpe -ne "true" -And -Not [string]::IsNullOrEmpty($Domain) -And (-not $cs.PartOfDomain -or $cs.Domain -ne $Domain)) {
		$errmsgs += @("* Computer not joined to domain [$Domain]. PartOfDomain=[$($cs.PartOfDomain)], Domain=[$($cs.Domain)].")
		$errorCount++
	}
} catch {
	Write-Error $_
}

# Show an error if any required TS hasn't run.
if ( $XHasTSOSDGUIRun -ne "true" ) {
	$errmsgs += @("* Child TS Not Run: OSD GUI")
	$errorCount++
}
if ( $XHasTSPartRun -ne "true" ) {
	$errmsgs += @("* Child TS Not Run: Partition and Format")
	$errorCount++
}
<#
if ( $XHasTSNetRun -ne "true" ) {
	$errmsgs += @("* Child TS Not Run: Network Drivers")
	$errorCount++
}
#>
if ( $XHasTSSoftwareRun -ne "true" ) {
	$errmsgs += @("* Child TS Not Run: Software Install")
	$errorCount++
}
if ( $XHasTSPostSetupRun -ne "true" ) {
	$errmsgs += @("* Child TS Not Run: Post-Setup")
	$errorCount++
}

# Formats error messages for the pop-up and email.
$errmsgs = $errmsgs -join "`r`n"
if( $xosdcompleted -eq "true" ) {
    $errmsgs += "`r`n>> NOTE: All other steps should have completed successfully."
} else {
	$errmsgs += "`r`n>> NOTE: May have exited early due to failed actions."
}
if ($runtimeHours) {
	$errmsgs += "`r`n>> Total Runtime Hours: $runTimeHours"
}
	
# Sends an email notificaton if an email address was set.
if (-Not $DisableEmail) {	
	$emailTo = $tsenv.Value("XOSDNotifyEmail")
	Write-Host "XOSDNotifyEmail: $emailTo"
	if ([string]::IsNullOrWhitespace($emailTo)) {
		$xosdnotifyemailchoice = $tsenv.Value("XOSDNotifyEmailChoice")
		Write-Host "XOSDNotifyEmailChoice: $xosdnotifyemailchoice"
		if ($xosdnotifyemailchoice -ne "NONE") {
			$emailTo = $xosdnotifyemailchoice
		}
	}
	if (-Not [string]::IsNullOrWhitespace($emailTo) -And $emailTo -like "*@*" -And -Not [string]::IsNullOrEmpty($EmailSender)) {
		if ($errorCount -le 0 -And $osdstatus -ne "Failure") {
			$emailSubject = "Imaging Success for $systemName"
			$emailPriority = "Normal"
			$body = $emailSubject + ". All required steps have been completed."
			if ($runtimeHours) {
				$body += "`r`n`r`nTotal Runtime Hours: $runtimeHours"
			}
		} else {
			if ($osdstatus -eq "Failure") {
				$emailSubject = "Imaging Failure for $systemName"
				$emailPriority = "High"
			} else {
				$emailSubject = "Imaging Partial Success for $systemName"
			}
			$_smtspackagename = $tsenv.Value("_SMSTSPackageName")
			$osdlogpath = ('{0}\{1}' -f '\\win.ad.jhu.edu\Data\osdlogs$', $_smtspackagename)
			$body = $emailSubject + ".`r`n" + $errmsgs + "`r`n`r`nSystem Name: " + $systemName + "`r`nLog Path: " + $osdlogpath
		}
		
		if (($XTBDCustomDrivers -Or $XInstallSoftwareUpdates) -And $osdstatus -ne "Failure") {
				$body += "`r`n"
				$etaStart = 0
				$etaEnd = 0
				if ($XTBDCustomDrivers) {
					$body += "`r`nCustom Drivers has been selected."
					$etaStart = 0.5
					$etaEnd = 1
				}
				if ($XInstallSoftwareUpdates) {
					$body += "`r`nSoftware Updates have been selected."
					$etaStart += 0.5
					$etaEnd += 1.5
				}
				$body += "`r`nThe task sequence will continue on to updating drivers or software updates. You should receive another email after all steps have been completed. Please note these steps are optional.`r`n`r`nEstimated time to final completion: $etaStart to $etaEnd hours"
		}

		$emailParams = @{
			From = $EmailSender
			To = $emailTo
			CC = $EmailSender
			Subject = $emailSubject
			Body = $body
			Priority = $emailPriority
			DeliveryNotificationOption = @("OnSuccess", "OnFailure")
			SmtpServer = $EmailSmtp
		}
		
		try {
			Send-MailMessage @emailParams -ErrorAction Stop
			Write-Host "Email sent to [$emailTo]"
		} catch {
			Write-Error $_
		}
	} else {
		Write-Warning "Email not sent. Invalid email address [$emailTo] or sender [$EmailSender]."
	}
} else {
	Write-Host "Email notification disabled."
}

# Log all the errors and warnings.
try {
    $currentIP = (Get-NetRoute -DestinationPrefix '0.0.0.0/0' -ErrorAction Stop | Sort-Object RouteMetric | Select-Object -First 1 | Get-NetIPAddress -AddressFamily IPv4 -ErrorAction Stop).IPAddress
} catch {
	Write-Error $_
	$currentIP = "UNKNOWN"
}
Write-Host "System Final Name: $systemName"
Write-Host "OSDStatus: $osdstatus"
Write-Host "Current IP: $currentIP"
Write-Host "XOSDCompleted: $xosdcompleted"
Write-Host "Total Runtime Hours: $runtimeHours"
Write-Host "Rename Computer Success (XOSDRenameSuccess): $xosdrenamesuccess"
Write-Host "Move Computer Success (XOSDMoveSuccess): $xosdmovesuccess"
Write-Host "OSDGUI TS Completed: $XHasTSOSDGUICompleted"
Write-Host "Partition TS Completed: $XHasTSPartCompleted"
Write-Host "Net Drivers TS Completed: $XHasTSNetCompleted"
Write-Host "Software TS Completed: $XHasTSSoftwareCompleted"
Write-Host "Post-Setup TS Completed: $XHasTSPostSetupCompleted"
Write-Host "Install Custom Drivers: $XTBDCustomDrivers"
Write-Host "Install Software Updates: $XInstallSoftwareUpdates"
Write-Host "Error Count: $errorCount"
Write-Host $errmsgs

# Further logging if we have any errors.
if ($errorCount -gt 0 -Or $osdstatus -eq "Failure") {
	if ($_smstsinwinpe -ne "true") {
		try {
			# Check current WMI consistency
			$repo = & winmgmt /verifyrepository 2>&1
			Write-Host $repo
		} catch {
			Write-Error $_
		}
		
		# Basic WMI query
		try {
			Get-CimInstance Win32_ComputerSystem -ErrorAction Stop | Out-Null
			Write-Host "Basic WMI Query: OK"
		}
		catch {
			Write-Host ("Basic WMI Query Error: " + $_.Exception.Message)
		}

		try {
			# Check and report on WBEM Provider errors
			$wbemErrorCount = Get-WinEvent -FilterHashtable @{
				LogName   = 'Microsoft-Windows-WMI-Activity/Operational'
				Level     = 2
				StartTime = (Get-Date).AddMinutes(-15)
			} -MaxEvents 50 | Where-Object {
			  $_.Message -match 'Provider|WBEM_E'
			} | Measure-Object | Select -ExpandProperty Count
			Write-Host ("Recent WBEM_E (WMI) errors: $wbemErrorCount")
		} catch {
			Write-Error $_
		}
	}
}

# If we have any actual errors then display a pop-up as well.
if ($errorCount -gt 0 -And -Not $DisablePopup) {
	$_popupTimeout = $PopupTimeout
	if ($osdstatus -ne "Failure") {
		$_popupTimeout = $PopupNonFatalTimeout
	}
	$wshell = New-Object -ComObject Wscript.Shell
	$wshell.Popup($errmsgs, $_popupTimeout, "Task Sequence Errors - $errorCount", 16+4096)
}

Stop-Transcript | Out-Null
[System.Environment]::Exit(0)