<# 
.DESCRIPTION
    This script identifies service accounts with passwords older than 5 months and sends a report via email.
.NOTES
    This script is intended to be run as a scheduled task or manually by an administrator. Requires RSAT module for Active Directory.
    Author: Matt Carras (mcarras8)
    Created: 12-03-2026
#>

# --- Configuration --
# Date to start notifications
$notificationDate = (Get-Date).AddMonths(-5)
# Search base for service accounts
$searchbase = "OU=USS-IT,OU=ServiceAccts,OU=USS,DC=win,DC=ad,DC=jhu,DC=edu"

# Email configuration for reports
$EMAIL_SMTP = 'smtp.johnshopkins.edu'
# If filled out, send error reports
$EMAIL_REPORT_FROM = 'USS IT Services <ussitservices@jhu.edu>'
# Can be string or array of strings.
$EMAIL_REPORT_TO = @('Jerome.Powell@jhu.edu', 'louie@jhu.edu', 'mcarras8@jhu.edu')
# -- End Configuration --

$accounts = Get-ADUser -SearchBase $searchbase -Filter 'PasswordLastSet -lt $notificationDate' -Properties PasswordLastSet, LastLogonDate, Enabled, Description | Select-Object Name, SamAccountName, PasswordLastSet, LastLogonDate, Enabled, Description | Sort-Object PasswordLastSet

Write-Output "Found $($accounts.Count) Service Accounts with Passwords Older than 5 Months"
if ($accounts.Count -gt 0) {
    $htmlTable = $accounts | ConvertTo-Html -Property Name, SamAccountName, PasswordLastSet, LastLogonDate, Enabled, Description -Head "<style>table { border-collapse: collapse; } th, td { border: 1px solid black; padding: 5px; }</style>" -Title "Service Accounts with Passwords Older than 5 Months"
    $emailParams = @{
			From = $EMAIL_REPORT_FROM
			To =  $EMAIL_REPORT_TO
			Subject = "[USS-IT Report] $($accounts.Count) Service Accounts with Passwords Older than 5 Months"
			Body = "<html><body><p>$($accounts.Count) Service Accounts with Passwords Older than 5 Months exist under [$searchbase].</p><br/>$htmlTable<br/><p>This report was sent from [${ENV:COMPUTERNAME}].</p></body></html>"
			DeliveryNotificationOption = @("OnSuccess", "OnFailure")
			SmtpServer = $EMAIL_SMTP
            BodyAsHtml = $true
		}
        try {
			Send-MailMessage @emailParams -ErrorAction Stop
			Write-Output "Email sent to [$($EMAIL_REPORT_TO -join '; ')]"
		} catch {
			Write-Error $_
            exit -1
		}
}