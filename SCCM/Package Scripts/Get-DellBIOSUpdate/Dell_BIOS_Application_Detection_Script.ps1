<#
  Detection Script for Dell BIOS Updates using the Get-DellBIOSUpdate.ps1 script.
  This is intended for Application Deployments.
  
  Author: Matt Carras (mcarras8)
  Created: 11-5-2026
  
  -- About Exit Codes and Output --
  Source: https://learn.microsoft.com/en-us/previous-versions/system-center/system-center-2012-R2/gg682159(v=technet.10)#to-use-a-custom-script-to-determine-the-presence-of-a-deployment-type
  
  ## TLDR
  - Any STDOUT output + 0 exit code = Installed
  - No output + 0 exit code = Not Installed
  - non-zero exit code = Failure, unknown status
  - STDERR output + 0 exit code = Failure, unknown status
  
Script exit code | Data read from STDOUT | Data read from STDERR | Script result | Application detection state
-----------------|-----------------------|-----------------------|---------------|----------------------------
0                | Empty                 | Empty                 | Success       | Not installed
0                | Empty                 | Not empty             | Failure       | Unknown
0                | Not empty             | Empty                 | Success       | Installed
0                | Not empty             | Not empty             | Success       | Installed
Non-zero value   | Empty                 | Empty                 | Failure       | Unknown
Non-zero value   | Empty                 | Not empty             | Failure       | Unknown
Non-zero value   | Not empty             | Empty                 | Failure       | Unknown
Non-zero value   | Not empty             | Not empty             | Failure       | Unknown
#>

# -- START FUNCTIONS --
function Get-DellSupportedModels {
	<#
		.SYNOPSIS
		Returns array of supported models from Dell's CatalogIndexPC.cab
		
		.DESCRIPTION
		Returns array of supported models from Dell's CatalogIndexPC.cab
	
		.OUTPUTS
		Supported models with SystemID, Model, URL, and Date
		
		.NOTES
		SystemID = System SKU.
		URL = Path on http://downloads.dell.com/ to CatalogIndexPCModel.xml. This contains all the driver and software downloads for that SKU-specific Model.
	#>
	[CmdletBinding()]
	param()
	
	$temproot = $script:_TEMPDIR
	if (!(Test-Path $script:_TEMPDIR)) { $null = New-Item -Path $script:_TEMPDIR -ItemType Directory -Force }
	
	$CabPathIndex = "$temproot\DellCabDownloads\CatalogIndexPC.cab"
	$DellCabExtractPath = "$temproot\DellCabDownloads\DellCabExtract"
	if (!(Test-Path $DellCabExtractPath)){$null = New-Item -Path $DellCabExtractPath -ItemType Directory -Force}
	
	# Pull down Dell XML CAB used in Dell Command Update, extract and Load
	# Write-Verbose "Downloading Dell PC Index Cab"
	try {
		Invoke-WebRequestDownload -Uri "https://downloads.dell.com/catalog/CatalogIndexPC.cab" -OutFile $CabPathIndex -Verbose:$VerbosePreference
	} catch {
		Write-Error "Error downloading [https://downloads.dell.com/catalog/CatalogIndexPC.cab]"
		throw
	}
	If(Test-Path "$DellCabExtractPath\DellSDPCatalogPC.xml"){Remove-Item -Path "$DellCabExtractPath\DellSDPCatalogPC.xml" -Force}
	Start-Sleep -Seconds 1
	if (test-path $DellCabExtractPath){Remove-Item -Path $DellCabExtractPath -Force -Recurse}
	$null = New-Item -Path $DellCabExtractPath -ItemType Directory
	#Write-Verbose "Expanding Dell PC Index Cab File..." 
	$null = expand $CabPathIndex $DellCabExtractPath\CatalogIndexPC.xml
	
	#Write-Verbose "Loading Dell PC Index Catalog XML.... can take awhile"
	[xml]$XMLIndex = Get-Content "$DellCabExtractPath\CatalogIndexPC.xml"
	
	
	$SupportedModels = $XMLIndex.ManifestIndex.GroupManifest
	$SupportedModelsObject = @()
	foreach ($SupportedModel in $SupportedModels){
		$SPInventory = New-Object -TypeName PSObject
		$SPInventory | Add-Member -MemberType NoteProperty -Name "SystemID" -Value "$($SupportedModel.SupportedSystems.Brand.Model.systemID)" -Force
		$SPInventory | Add-Member -MemberType NoteProperty -Name "Model" -Value "$($SupportedModel.SupportedSystems.Brand.Model.Display.'#cdata-section')"  -Force
		$SPInventory | Add-Member -MemberType NoteProperty -Name "URL" -Value "$($SupportedModel.ManifestInformation.path)" -Force
		$SPInventory | Add-Member -MemberType NoteProperty -Name "Date" -Value "$($SupportedModel.ManifestInformation.version)" -Force		
		$SupportedModelsObject += $SPInventory 
	}
	return $SupportedModelsObject
}

function Check-DellBIOSUpdate {
	<#
		.SYNOPSIS
		Returns object with Newest BIOS Available
		
		.DESCRIPTION
		Returns object with Newest BIOS Available
		
		.OUTPUTS
		Object with Path, BIOSVersion
		$null if no update available
		
		.NOTES
		Path = URL path on http://downloads.dell.com/ to BIOS update.
	#>
	[CmdletBinding()]
	param()
	
	$temproot = $script:_TEMPDIR
	if (!(Test-Path $script:_TEMPDIR)) { $null = New-Item -Path  $script:_TEMPDIR -ItemType Directory -Force }
	
	$CabPathIndexModel = "$temproot\DellCabDownloads\CatalogIndexModel.cab"
	$DellCabExtractPath = "$temproot\DellCabDownloads\DellCabExtract"
	if (!(Test-Path $DellCabExtractPath)){$null = New-Item -Path $DellCabExtractPath -ItemType Directory -Force}
	
	try {
		$SystemSKUNumber = (Get-CimInstance -ClassName Win32_ComputerSystem).SystemSKUNumber
	} catch {
		Write-Error "Error getting system SKU."
		throw
	}
	#Write-Verbose "Using Dell Catalog to get Latest BIOS Version for SKU [$SystemSKUNumber]"
	try {
		$DellSKUs = Get-DellSupportedModels
	} catch {
		throw
	}
	if (($DellSKUs | Measure).Count -le 0) {
		Write-Error "Error parsing Dell PC Index Catalog"
		throw
	}
	$DellSKU = $DellSKUs | Where-Object {$_.systemID -match $SystemSKUNumber} | Select-Object -First 1
	if (-Not $DellSKU) {
		Write-Error "Dell SKU [$SystemSKUNumber] not found in Dell PC Index Catalog"
		throw
	}
	#Write-Verbose "Using Catalog URI [$($DellSKU.URL)] from Model [$($DellSKU.Model)]"
	if (Test-Path $CabPathIndexModel){Remove-Item -Path $CabPathIndexModel -Force}
	try {
		Invoke-WebRequestDownload -Uri "http://downloads.dell.com/$($DellSKU.URL)" -OutFile $CabPathIndexModel -Verbose:$VerbosePreference
	} catch {
		Write-Error "Error downloading [http://downloads.dell.com/$($DellSKU.URL)]"
		throw
	}
	#Write-Verbose "Extracting Dell Catalog for Model [$($DellSKU.Model)]"
	$null = expand $CabPathIndexModel $DellCabExtractPath\CatalogIndexPCModel.xml
	[xml]$XMLIndexCAB = Get-Content "$DellCabExtractPath\CatalogIndexPCModel.xml"
	
	$NewestBIOSAvailable = $XMLIndexCAB.Manifest.SoftwareComponent | Where-Object {$_.ComponentType.value -eq "BIOS" -And -Not [string]::IsNullOrWhitespace($_.Path)} | Select Path,@{N="BIOSVersion"; E={ [Version]$_.vendorVersion }} | Sort -Descending BIOSVersion | Select -First 1
	
	try {
		$CurrentBIOSVersion = [Version](Get-CIMInstance -Class Win32_BIOS -Property SMBIOSBIOSVersion | Select -ExpandProperty SMBIOSBIOSVersion)
	} catch {
		Write-Error "Error getting current BIOS version."
		throw
	}
	
	#Write-Verbose "Current BIOS version: $CurrentBIOSVersion"
	#Write-Verbose "Newest BIOS version: $($NewestBIOSAvailable.BIOSVersion)"
	if ($CurrentBIOSVersion -lt $NewestBIOSAvailable.BIOSVersion) {
		return $NewestBIOSAvailable
	}
	#Write-Verbose "No BIOS Update available."
	
	return $null
}
# -- END FUNCTIONS --

try {
    if (Check-DellBIOSUpdate -eq $null) {
      Write-Host "No Dell BIOS update available."
    }
} catch {
	[System.Environment]::Exit(1)
}

[System.Environment]::Exit(0)