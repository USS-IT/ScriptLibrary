<#
  Detection Script for Dell BIOS Updates using the Get-DellBIOSUpdate.ps1 script.
  This is intended for Compliance Discovery Scripts.
  
  Compliant: "No Dell BIOS update available."
  
  Author: Matt Carras (mcarras8)
  Created: 12-10-2026
#>

# -- START CONFIGURATION --
$script:_TEMPDIR = "$env:windir\Temp\DellBIOSUpdate"
# -- END CONFIGURATION --

# -- START FUNCTIONS --
function Invoke-WebRequestDownload {
	<#
		.SYNOPSIS
		Downloads a file with error-handling and retries
		
		.DESCRIPTION
		Downloads a file with error-handling and retries
		
		.PARAMETER Uri
		Uri path to web resource to download
		
		.PARAMETER OutFile
		Path for output file
		
		.PARAMETER MaxRetries
		Maximum number of retries on supported errors. Default is 5.
		
		.PARAMETER RetryDelaySeconds
		Number of seconds to sleep between attempts. Default is 3.
		
		.PARAMETER UseExponentialBackoff
		If set, increase delay exponentially based on number of attempts.
		
		.OUTPUTS
		Path to output file if successful
		
		.NOTES
		Retries on invalid status codes, 408, 429, or >= 500
	#>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)]
        [string]$Uri,

        [Parameter(Mandatory)]
        [string]$OutFile,
		
		[Parameter(Mandatory=$false)]
		[ValidateRange(0, [int]::MaxValue)]
        [int]$MaxRetries = 5,
		
		[Parameter(Mandatory=$false)]
		[ValidateRange(0, [int]::MaxValue)]
        [int]$RetryDelaySeconds = 3,

		[Parameter(Mandatory=$false)]
        [switch]$UseExponentialBackoff
    )

    $attempt = 0

    while ($attempt -lt $MaxRetries -Or $MaxRetries -eq 0) {
        try {
            $attempt++

            Write-Verbose "Attempt $attempt - Downloading [$Uri]"

            Invoke-WebRequest -Uri $Uri -OutFile $OutFile -UseBasicParsing -ErrorAction Stop

			if (!(Test-Path $OutFile)) { 
				Write-Error "[$OutFile] not found after download"
				throw
			}
			
            # Success
            Write-Verbose "Download to [$OutFile] succeeded"
			
			return
        }
        catch {
            $isLastAttempt = ($attempt -ge $MaxRetries)

            # Extract useful error info
            $message = $_.Exception.Message

            Write-Warning "Attempt $attempt failed: $message"

            # Optional: only retry transient HTTP errors
            $statusCode = $null
            if ($_.Exception.Response -and $_.Exception.Response.StatusCode) {
                $statusCode = [int]$_.Exception.Response.StatusCode
            }

            $retryable =
                -not $statusCode -or               # network/DNS/etc
                ($statusCode -ge 500) -or         # server errors
                ($statusCode -in 408,429)         # timeout / throttling

            if (-not $retryable -or $isLastAttempt) {
                break
            }

            # Delay logic
            if ($UseExponentialBackoff) {
                $delay = [math]::Pow($RetryDelaySeconds, $attempts)
            }
            else {
                $delay = $RetryDelaySeconds
            }

            Write-Verbose "Retrying in $delay seconds..."
            Start-Sleep -Seconds $delay
        }
    }
	
	Write-Error "Download failed after $attempt attempts."
    throw
}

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
		Write-Error "Error downloading [https://downloads.dell.com/catalog/CatalogIndexPC.cab]: $($_)"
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
		Write-Error "Error getting system SKU: $($_.Exception.Message)"
		throw
	}
	#Write-Verbose "Using Dell Catalog to get Latest BIOS Version for SKU [$SystemSKUNumber]"
	try {
		$DellSKUs = Get-DellSupportedModels
	} catch {
		Write-Error $_
		throw
	}
	if (($DellSKUs | Measure).Count -le 0) {
		Write-Error "Error parsing Dell PC Index Catalog: $($_.Exception.Message)"
		throw
	}
	$DellSKU = $DellSKUs | Where-Object {$_.systemID -match $SystemSKUNumber} | Select-Object -First 1
	if (-Not $DellSKU) {
		Write-Error "Dell SKU [$SystemSKUNumber] not found in Dell PC Index Catalog: $($_)"
		throw
	}
	#Write-Verbose "Using Catalog URI [$($DellSKU.URL)] from Model [$($DellSKU.Model)]"
	if (Test-Path $CabPathIndexModel){Remove-Item -Path $CabPathIndexModel -Force}
	try {
		Invoke-WebRequestDownload -Uri "http://downloads.dell.com/$($DellSKU.URL)" -OutFile $CabPathIndexModel
	} catch {
		Write-Error "Error downloading [http://downloads.dell.com/$($DellSKU.URL)]: $($_)"
		throw
	}
	#Write-Verbose "Extracting Dell Catalog for Model [$($DellSKU.Model)]"
	$null = expand $CabPathIndexModel $DellCabExtractPath\CatalogIndexPCModel.xml
	[xml]$XMLIndexCAB = Get-Content "$DellCabExtractPath\CatalogIndexPCModel.xml"
	
	$NewestBIOSAvailable = $XMLIndexCAB.Manifest.SoftwareComponent | Where-Object {$_.ComponentType.value -eq "BIOS" -And -Not [string]::IsNullOrWhitespace($_.Path)} | Select Path,@{N="BIOSVersion"; E={ [Version]$_.vendorVersion }} | Sort -Descending BIOSVersion | Select -First 1
	
	try {
		$CurrentBIOSVersion = [Version](Get-CIMInstance -Class Win32_BIOS -Property SMBIOSBIOSVersion | Select -ExpandProperty SMBIOSBIOSVersion)
	} catch {
		Write-Error "Error getting current BIOS version: $($_)"
		throw
	}
	
	if ($CurrentBIOSVersion -lt $NewestBIOSAvailable.BIOSVersion) {
		Write-Output "Current BIOS version: $CurrentBIOSVersion"
		Write-Output "Newest BIOS version: $($NewestBIOSAvailable.BIOSVersion)"
		return $NewestBIOSAvailable
	}
	Write-Output "No BIOS Update available."
	
	return $null
}
# -- END FUNCTIONS --

try {
	Check-DellBIOSUpdate | Out-Null
} catch {
	exit 1
}

exit 0