# Exports Windows upgrade results parsed from the osdlogs folder.
param(
	[Parameter(Mandatory=$false)]
    [string[]] $LogDir = @(
		'\\win.ad.jhu.edu\cloud\osdlogs$\USS-ECI Upgrade Win11 25H2 x64 2026.08-V1.1',
		'\\win.ad.jhu.edu\cloud\osdlogs$\USS-ECI Upgrade Win11 25H2 x64 2026.08-V1.2'
	),

	[Parameter(Mandatory=$true)]
	[string] $CSV
)

$allresults = [System.Collections.ArrayList]::new()
foreach ($dir in $LogDir) {
	if (-Not (Test-Path $dir) ) {
		Write-Error "[$dir] does not exist or is not accessible."
		continue
	}

	Write-Host "Searching [$dir] for result directories..."
	$results = Get-ChildItem -Path (Join-Path $dir '\*') -Directory | foreach {
		try {
			$foldername = $_.FullName -split '\\' | Select -Last 1
			if (-Not $foldername) {
				Write-Warning "Problem parsing [$($_.FullName)]"
				continue
			}
		} catch {
			Write-Warning "Error parsing [$($_.FullName)]: $($_.Exception.Message)"
		}
		
		Write-Host "Found [$($_.FullName)] with folder name [$foldername]. Parsing folder name and setup files..."
		
		# Folders names are constructed by the ECI upgrade task sequence.
		# Example: USS-AC-56NYL84.2026.08.04@12.22.18.rollback_success
		if ($foldername -match "([^\.]+)\.([\d\.]+)@([\d\s\.]+)\.(.+)`$") {
			$systemName = $Matches[1]
			$logDate = $Matches[2]
			$logTime = $Matches[3]
			$logResult = $Matches[4]
			$lastop = $null
			$lastop_error = $null
			$cr_error = $null
			$upgradeStart = $null
			$upgradeEnd = $null
			$rollbackStart = $null
			$rollbackEnd = $null
			$hostosversion = $null
			$model = $null
			$bios = $null
			$uefica2023 = $null

			$diagfp = Join-Path $_.FullName 'setupdiagresults.log'
			if (-Not (Test-Path $diagfp )) {
				Write-Warning "Cannot find file: [$diagfp], skipping setup file parsing with result [$logResult]"
			} else {
				# Parse the setupdiagresults.log file for keywords.
				$content = Get-Content $diagfp -Raw
				if ($content -match "Last Operation = (.+)") {
					$lastop = $Matches[1]
				}
				if ($content -match "Error = (.+)") {
					$lastop_error = $Matches[1]
				}
				if ([string]::IsNullOrEmpty($lastop) -And [string]::IsNullOrEmpty($lastop_error) -And $logResult -match 'failure') {
					$lastop_error = 'UNKNOWN'
				}
				if ($content -match "UpdateStartTime = (.+)") {
					$upgradeStart = $Matches[1]
				}
				if ($content -match "UpdateEndTime = (.+)") {
					$upgradeEnd = $Matches[1]
				}
				if ($content -match "RollbackStartTime = (.+)") {
					$rollbackStart = $Matches[1]
				}
				if ($content -match "RollbackEndTime = (.+)") {
					$rollbackEnd = $Matches[1]
				}
				if ($content -match "HostOSVersion = (.+)") {
					$hostosversion = $Matches[1]
				}
			}

			if ($logResult -eq 'noUpg_failure') {
				$smstslog = Join-Path $_.FullName 'smsts.log'
				if (-Not (Test-Path $smstslog)) {
					Write-Warning "Cannot find file: [$smstslog], skipping smsts log parsing"
				} else {
					# Parse the smsts.log file for keywords. We may have multiple matches.
					$content = Get-Content $smstslog -Raw
					if ($content -match "<\!\[LOG\[([^\]]+ validation failed\.)") {
						$cr_error = $Matches[1]
						Write-Host "CR Error found: [$cr_error]"
					}
				}
			} else {
				Write-Host "Log result is not 'noUpg_failure', skipping smsts log parsing"
			}

			$eventlogdir = Join-Path $_.FullName 'EventLogs'
			if (-Not (Test-Path  $eventlogdir)) {
				Write-Warning "Cannot find file: [$eventlogdir], skipping event log parsing"
			} else {
				$eventlogfp = (Get-ChildItem -Path $eventlogdir -Filter '*_UpgradeSummary_*.txt' -File | Sort-Object LastWriteTime -Descending | Select-Object -First 1).FullName
				if (-Not $eventlogfp) {
					Write-Warning "Cannot find latest Upgrade Summary file, skipping event log parsing"
				} else {
					# Parse the event log file for keywords.
					$content = Get-Content $eventlogfp -Raw
					if ($content -match "Model[^:]+: (.+)") {
						$model = $Matches[1]
					}
					if ($content -match "BIOS[^:]+: (.+)") {
						$bios = $Matches[1]
					}
					if ($content -match "UEFICA2023[^:]+: (.+)") {
						$uefica2023 = $Matches[1]
					}
					if ($content -match "OS[^:]+: Microsoft Windows 11 Enterprise Build (\d+)" -And $Matches[1] -ne $null) {
						$finalosversion = [int]$Matches[1]
					}
				}
			}
			

			$o = [PSCustomObject] @{
				'System' = $systemName
				'Result' = $logResult
				'Date' = $logDate
				'Time' = $logTime
				'Error' = $lastop_error
				'Last Op before Error' = $lastop
				'CR Error' = $cr_error
				'Upgrade Start Time' = $upgradeStart
				'Upgrade End Time' = $upgradeEnd
				'Rollback Start Time' = $rollbackStart
				'Rollback End Time' = $rollbackEnd
				'Host OS' = $hostosversion
				'Final OS' = $finalosversion
				'Model' = $model
				'BIOS Version' = $bios
				'UEFICA2023 Status' = $uefica2023
				'Log Path' = $_.FullName
			}
			[void]$allresults.Add($o)
		} else {
			Write-Warning "Problem parsing folder name [$foldername] for [$($_.FullName)]"
		}
	}
}

if (-Not $allresults -Or $allresults.Count -eq 0) {
	Write-Host "** No results to export."
} else {
	Write-Host "** Exporting $($allresults.Count) results to [$CSV]..."

	# Sort by date & time.
	$sorted = @($allresults | Sort-Object Date, Time)
	$total  = $sorted.Count

	# Pass 1: attempt # per row (parallel array, no reference-keyed hashtable)
	# and whether each system has any success.
	$sysInfo     = @{}
	$successfulUpgrades = 0
	$rollbacks = 0
	$rollbacksWithSuccess = 0
	$alreadyUpgraded = 0

	for ($i = 0; $i -lt $total; $i++) {
		$row = $sorted[$i]
		$sys = $row.System

		if (-not $sysInfo.ContainsKey($sys)) { $sysInfo[$sys] = @{ Count = 0 } }

		$n = 1 + [int]$sysInfo[$sys].Count     # missing key -> $null -> 0
		$sysInfo[$sys].Count = $n

		if ($row.Result -eq 'upgrade_success') { 
			$sysInfo[$sys].hasSuccess = $true
		} elseif ($row.Result -match 'rollback') {
			$sysInfo[$sys].hasRollback = $true
		} elseif ($row.Result -eq 'noUpg_failure') {
			$sysInfo[$sys].hasNoUpgFailure = $true
		}
		if ($sysInfo[$sys].LastBuild -eq $null -Or
			($row.'Final OS' -ne $null -And 
			$row.'Final OS' -gt $sysInfo[$sys].LastBuild)
		) {
			$sysInfo[$sys].LastBuild = $row.'Final OS'
		}
	}

	foreach ($sys in $sysInfo.Keys) {
		if ($sysInfo[$sys].hasRollback) {
			$rollbacks++
		}
		if ($sysInfo[$sys].hasSuccess) {
			$successfulUpgrades++
		}
		if ($sysInfo[$sys].hasRollback -And -Not $sysInfo[$sys].hasSuccess) {
			$rollbacksWithSuccess++
		}
		if ($sysInfo[$sys].LastBuild -is [int] -And 
			$sysInfo[$sys].hasNoUpgFailure -And 
			-Not [bool]$sysInfo[$sys].hasSuccess -And 
			$sysInfo[$sys].LastBuild -ge 26200) {
			$alreadyUpgraded++
		}
	}

	# Pass 2: build output objects directly.
	$output = for ($i = 0; $i -lt $total; $i++) {
		$row = $sorted[$i]
		[pscustomobject][ordered]@{
			'System'               = $row.System
			'Result'               = $row.Result
			'Date'                 = $row.Date
			'Time'                 = $row.Time
			'Eventual Success'     = if ($row.Result -ne 'upgrade_success') { [bool]$sysInfo[$row.System].hasSuccess } else { '' }
			'Attempt'              = [int]$sysInfo[$row.System].Count
			'Error'                = $row.Error
			'Last Op before Error' = $row.'Last Op before Error'
			'CR Error'             = $row.'CR Error'
			'Upgrade Start Time'   = $row.'Upgrade Start Time'
			'Upgrade End Time'     = $row.'Upgrade End Time'
			'Rollback Start Time'  = $row.'Rollback Start Time'
			'Rollback End Time'    = $row.'Rollback End Time'
			'Host OS'              = $row.'Host OS'
			'Final OS'             = $row.'Final OS'
			'Model'                = $row.Model
			'BIOS Version'         = $row.'BIOS Version'
			'UEFICA2023 Status'    = $row.'UEFICA2023 Status'
			'Log Path'             = $row.'Log Path'
		}
	}
	
	Write-Host "** Exporting results to [$CSV]..."
	$output | Export-CSV -NoTypeInformation $CSV

	$sysCount = $sysInfo.Keys.Count

	Write-Host "**"
	Write-Host "** Summary"
	Write-Host "Total unique systems: $sysCount"
	Write-Host "Successful Upgrades: $(($output | Where-Object { [bool]$sysInfo[$_.System].hasSuccess } | Measure-Object).Count)"
	Write-Host "Rollbacks: $(($output | Where-Object { [bool]$sysInfo[$_.System].hasRollback } | Measure-Object).Count)"
	Write-Host "Rollbacks with Eventual Success: $(($output | Where-Object { [bool]$sysInfo[$_.System].hasRollback -And -Not [bool]$sysInfo[$_.System].hasSuccess } | Measure-Object).Count)"
}