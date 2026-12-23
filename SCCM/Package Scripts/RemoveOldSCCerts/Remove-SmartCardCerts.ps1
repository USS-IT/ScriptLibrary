<#
.SYNOPSIS
    Removes smartcard certificates that match the given issuer, template and subject filters from the CurrentUser\My store of the current user, or of every user with -All.

.DESCRIPTION
    - Template is read directly from the certificate's template extensions:
        1.3.6.1.4.1.311.21.7  Certificate Template Information (v2+ templates, OID)
        1.3.6.1.4.1.311.20.2  Certificate Template Name       (v1 templates, name)
    - UPN is read from the Subject Alternative Name (otherName 1.3.6.1.4.1.311.20.2.3).

    A certificate must pass every filter that is given to be removed:
        1. Issuer matches -IssuerDN (order/spacing insensitive). Optional.
        2. Template: if -TemplateOids is given, the certificate's template OID is checked
           first. Otherwise, or if the OID is missing or not listed, the template name is
           checked against -TemplateNames. A name match while -TemplateOids was given
           produces a warning, as the certificate may come from a different template
           that has the same name (e.g. a re-created template).
        3. Subject: if -SubjectUPN is given and the certificate has a UPN, the UPN decides.
           A certificate whose UPN is not listed is NOT removed, even if -Subject matches
           (a warning is shown, as this usually means two people share a name).
           -Subject is used for certificates without a UPN, or when -SubjectUPN is not given.

    At least one of -TemplateNames / -TemplateOids is required, and at least one of
    -IssuerDN / -Subject / -SubjectUPN, so a template alone never selects every
    certificate on the machine. Without -IssuerDN a warning is shown: certificates from
    every issuer match, including users' current certificates if the same template is
    still in use.

    Use -Verbose to see every cert in the store and which filter rejected it.
    Use -WhatIf to see which certs would be removed without actually removing them,
    or -Confirm to be prompted before each removal.

    Note: smartcard / YubiKey certs only appear in the store while the token is
    inserted and the Smart Card service has propagated them to the user store.

    With -All, each user's CurrentUser\My store is read directly from disk instead of
    through the certificate store API (which needs that user's logon token):
        HKU\<SID>\Software\Microsoft\SystemCertificates\My\Certificates\<thumbprint>
        <AppData>\Microsoft\SystemCertificates\My\Certificates\<thumbprint>
    The NTUSER.DAT hive of a user who is not logged on is loaded temporarily and
    unloaded afterwards. Removing a certificate deletes its registry key / file; any
    software private key container it was linked to is left in place (smartcard keys
    live on the card and are not touched).

.PARAMETER IssuerDN
    Issuer distinguished name(s), e.g. "CN=CA-01, DC=constco, DC=com".
    Copy it from the "Issuer:" line of certutil -user -store my.

.PARAMETER TemplateNames
    Template names (display name or CN) to match. Used when -TemplateOids is not given,
    or as a fallback when the certificate's template OID is missing or not listed.
    Names of v2+ templates are resolved through Active Directory, which can fail when
    the machine is off the network; matching on -TemplateOids avoids this.

.PARAMETER TemplateOids
    Template OIDs to match (most reliable; see TemplateOid in -Verbose output).

.PARAMETER Subject
    Subjects to match. A value containing "=" is compared with the certificate's full
    subject DN (order/spacing/case insensitive); any other value is compared with the
    certificate's most specific CN (case insensitive), e.g. 'Jane Doe'.

.PARAMETER SubjectUPN
    User principal names to match against the UPN in the certificate's Subject
    Alternative Name (case insensitive), e.g. 'jdoe1@constco.com'. Takes priority over
    -Subject for certificates that have a UPN.

.PARAMETER All
    Search the CurrentUser\My store of every user profile on the machine (logged on or not)
    instead of only the user running the script. Requires an elevated session
    (SYSTEM or a local administrator); no user credentials are needed or accepted.

.EXAMPLE
    .\Remove-SmartCardCerts.ps1 -IssuerDN "CN=CA-01, DC=constco, DC=com" -TemplateNames 'SmartcardLogon' -WhatIf -Verbose
.EXAMPLE
    .\Remove-SmartCardCerts.ps1 -IssuerDN "CN=CA-01, DC=constco, DC=com" -TemplateNames 'SmartcardLogon' -All
.EXAMPLE
    .\Remove-SmartCardCerts.ps1 -IssuerDN "CN=CA-01, DC=constco, DC=com" -TemplateOids '1.3.6.1.4.1.311.21.8.1.2' -TemplateNames 'JHSmartcard' -SubjectUPN (Get-Content .\users.txt) -All -WhatIf -Verbose
.NOTES
    Author: Matt Carras (mcarras8)
    Created: 12-23-26
#>
[CmdletBinding(SupportsShouldProcess)]
param(
    [string[]]$IssuerDN = @(),
    [string[]]$TemplateNames = @(),
    [string[]]$TemplateOids = @(),
    [string[]]$Subject = @(),
    [string[]]$SubjectUPN = @(),
    [switch]$All
)

$ErrorActionPreference = 'Stop'

# Drop blank entries (e.g. empty lines from Get-Content) and surrounding whitespace.
$IssuerDN      = @($IssuerDN      | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })
$TemplateNames = @($TemplateNames | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })
$TemplateOids  = @($TemplateOids  | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })
$Subject       = @($Subject       | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })
$SubjectUPN    = @($SubjectUPN    | Where-Object { $_ -and $_.Trim() } | ForEach-Object { $_.Trim() })

if ($TemplateNames.Count -eq 0 -and $TemplateOids.Count -eq 0) {
    throw 'Specify -TemplateNames and/or -TemplateOids.'
}
if ($IssuerDN.Count -eq 0 -and $Subject.Count -eq 0 -and $SubjectUPN.Count -eq 0) {
    throw 'Specify at least one of -IssuerDN, -Subject or -SubjectUPN; a template filter alone would match every user''s certificates.'
}
if ($IssuerDN.Count -eq 0) {
    Write-Warning 'No -IssuerDN given: certificates from every issuer will match, including current certificates issued from the same template.'
}

#region Helpers
# Order-, spacing- and case-insensitive DN normalisation (respects quoted values).
function ConvertTo-NormalizedDN([string]$dn) {
    $parts = [regex]::Split($dn, ',(?=(?:[^"]*"[^"]*")*[^"]*$)') | ForEach-Object {
        ($_.Trim() -replace '\s*=\s*', '=' -replace '^(?i)st=', 's=').ToLowerInvariant()
    } | Where-Object { $_ } | Sort-Object
    @($parts) -join ','
}

# Minimal DER reader: returns the length at $Bytes[$Pos] and advances $Pos past it.
function Read-DerLength([byte[]]$Bytes, [ref]$Pos) {
    $b = $Bytes[$Pos.Value]; $Pos.Value++
    if ($b -lt 0x80) { return [int]$b }
    $count = $b -band 0x7F
    $len = 0
    for ($n = 0; $n -lt $count; $n++) {
        $len = ($len * 256) + $Bytes[$Pos.Value]; $Pos.Value++
    }
    return $len
}

# Decodes DER OID content bytes into dotted notation.
function ConvertFrom-OidBytes([byte[]]$Bytes) {
    $first = [int][math]::Floor($Bytes[0] / 40)
    $second = $Bytes[0] % 40
    $parts = [System.Collections.Generic.List[string]]::new()
    $parts.Add("$first"); $parts.Add("$second")
    $val = [long]0
    for ($i = 1; $i -lt $Bytes.Length; $i++) {
        $val = ($val * 128) + ($Bytes[$i] -band 0x7F)
        if (($Bytes[$i] -band 0x80) -eq 0) { $parts.Add("$val"); $val = 0 }
    }
    return ($parts -join '.')
}

# Returns @{ Oid = ...; Names = @(...) } describing the certificate's template.
function Get-CertTemplateInfo([System.Security.Cryptography.X509Certificates.X509Certificate2]$Cert) {
    $names = [System.Collections.Generic.List[string]]::new()
    $oid = $null

    # v2+ templates: SEQUENCE { OID templateID, INTEGER major, INTEGER minor }
    $ext = $Cert.Extensions | Where-Object { $_.Oid.Value -eq '1.3.6.1.4.1.311.21.7' } | Select-Object -First 1
    if ($ext) {
        try {
            $raw = [byte[]]$ext.RawData
            $pos = 0
            if ($raw[$pos] -eq 0x30) {
                $pos++
                [void](Read-DerLength $raw ([ref]$pos))
                if ($raw[$pos] -eq 0x06) {
                    $pos++
                    $oidLen = Read-DerLength $raw ([ref]$pos)
                    $oidBytes = $raw[$pos..($pos + $oidLen - 1)]
                    $oid = ConvertFrom-OidBytes ([byte[]]$oidBytes)
                }
            }
        } catch { Write-Verbose "Could not parse template extension on $($Cert.Thumbprint): $_" }

        # Friendly name via Windows OID lookup (only resolves if Windows can map the AD template OID)
        if ($oid) {
            try {
                $fn = ([System.Security.Cryptography.Oid]::new($oid)).FriendlyName
                if ($fn) { $names.Add($fn) }
            } catch { }
        }

        # Fallback: pull "Template=<name>(<oid>)" out of Windows' formatted text.
        # If Windows could not resolve the OID there is no "(oid)" part and no name -
        # that case is handled by matching on -TemplateOids instead.
        try {
            $fmt = $ext.Format($false)
            if ($fmt -match '=\s*(?<n>[^(\r\n]+?)\s*\(\s*\d+(\.\d+)+\s*\)') {
                $names.Add($Matches['n'].Trim())
            }
        } catch { }
    }

    # v1 templates: BMPString containing the template name
    $ext1 = $Cert.Extensions | Where-Object { $_.Oid.Value -eq '1.3.6.1.4.1.311.20.2' } | Select-Object -First 1
    if ($ext1) {
        try {
            $raw = [byte[]]$ext1.RawData
            if ($raw[0] -eq 0x1E) {
                $pos = 1
                $len = Read-DerLength $raw ([ref]$pos)
                $names.Add([System.Text.Encoding]::BigEndianUnicode.GetString($raw, $pos, $len))
            }
        } catch { }
    }

    [pscustomobject]@{
        Oid   = $oid
        Names = @($names | Select-Object -Unique)
    }
}

# Returns the UPN(s) in the certificate's Subject Alternative Name (2.5.29.17).
# Parsed from DER rather than Format() text, which is localised, and without
# System.Formats.Asn1, which Windows PowerShell 5.1 does not have.
#   GeneralNames ::= SEQUENCE OF GeneralName
#   otherName    ::= [0] { type-id OID, [0] EXPLICIT value }   UPN type-id = 1.3.6.1.4.1.311.20.2.3
function Get-CertUpn([System.Security.Cryptography.X509Certificates.X509Certificate2]$Cert) {
    $ext = $Cert.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.17' } | Select-Object -First 1
    if (-not $ext) { return }
    try {
        $raw = [byte[]]$ext.RawData
        if ($raw[0] -ne 0x30) { return }
        $pos = 1
        $seqLen = Read-DerLength $raw ([ref]$pos)
        $end = [Math]::Min($pos + $seqLen, $raw.Length)
        while ($pos -lt $end) {
            $tag = $raw[$pos]; $pos++
            $len = Read-DerLength $raw ([ref]$pos)
            $next = $pos + $len
            if ($tag -eq 0xA0 -and $raw[$pos] -eq 0x06) {
                $p = $pos + 1
                $oidLen = Read-DerLength $raw ([ref]$p)
                $typeId = ConvertFrom-OidBytes ([byte[]]$raw[$p..($p + $oidLen - 1)])
                $p += $oidLen
                if ($typeId -eq '1.3.6.1.4.1.311.20.2.3' -and $raw[$p] -eq 0xA0) {
                    $p++
                    [void](Read-DerLength $raw ([ref]$p))
                    $strTag = $raw[$p]; $p++
                    $strLen = Read-DerLength $raw ([ref]$p)
                    switch ($strTag) {
                        0x0C { [System.Text.Encoding]::UTF8.GetString($raw, $p, $strLen) }              # UTF8String (standard)
                        0x16 { [System.Text.Encoding]::ASCII.GetString($raw, $p, $strLen) }             # IA5String
                        0x13 { [System.Text.Encoding]::ASCII.GetString($raw, $p, $strLen) }             # PrintableString
                        0x1E { [System.Text.Encoding]::BigEndianUnicode.GetString($raw, $p, $strLen) }  # BMPString
                    }
                }
            }
            $pos = $next
        }
    } catch { Write-Verbose "Could not parse Subject Alternative Name on $($Cert.Thumbprint): $_" }
}

# True for a plausible UPN: one "@" with text on both sides and no whitespace.
function Test-ValidUpn([string]$Upn) {
    [bool]($Upn -match '^[^@\s]+@[^@\s]+$')
}

# Most specific CN of the subject. .NET shows the subject leaf-first
# ("CN=Jane Doe, OU=Staff, DC=..."), so the first CN is the person, not e.g. "CN=Users".
function Get-SubjectCn([string]$SubjectDN) {
    foreach ($part in [regex]::Split($SubjectDN, ',(?=(?:[^"]*"[^"]*")*[^"]*$)')) {
        if ($part.Trim() -match '^(?i)CN\s*=\s*(?<v>.*)$') {
            return $Matches['v'].Trim().Trim('"')
        }
    }
}

# Parses a serialized certificate store element - the format of both the registry "Blob"
# value and the roaming store files: a run of { UInt32 PropId; UInt32 Reserved; UInt32 Length; Data }.
#   PropId 32 (CERT_CERT_PROP_ID)          = the DER-encoded certificate
#   PropId 2  (CERT_KEY_PROV_INFO_PROP_ID) = link to a private key (software container or smartcard)
function ConvertFrom-SerializedCert([byte[]]$Blob) {
    $pos = 0
    $cert = $null
    $hasKeyLink = $false
    while ($pos + 12 -le $Blob.Length) {
        $propId = [BitConverter]::ToUInt32($Blob, $pos)
        $len    = [long][BitConverter]::ToUInt32($Blob, $pos + 8)
        $pos   += 12
        if ($pos + $len -gt $Blob.Length) { break }
        if ($propId -eq 2) {
            $hasKeyLink = $true
        } elseif ($propId -eq 32) {
            $der = [byte[]]::new($len)
            [Array]::Copy($Blob, $pos, $der, 0, $len)
            $cert = [System.Security.Cryptography.X509Certificates.X509Certificate2]::new($der)
        }
        $pos += [int]$len
    }
    if (-not $cert) { throw 'No certificate found in serialized store element.' }
    [pscustomobject]@{ Cert = $cert; HasKeyLink = $hasKeyLink }
}

# Runs reg.exe without letting its stderr become a terminating error under ErrorActionPreference=Stop.
function Invoke-Reg([string[]]$Arguments) {
    $ErrorActionPreference = 'Continue'
    $out = & reg.exe @Arguments 2>&1
    [pscustomobject]@{ ExitCode = $LASTEXITCODE; Output = (($out | Out-String).Trim()) }
}

# True when running as SYSTEM or an elevated administrator.
function Test-IsElevated {
    $principal = [System.Security.Principal.WindowsPrincipal][System.Security.Principal.WindowsIdentity]::GetCurrent()
    $principal.IsInRole([System.Security.Principal.WindowsBuiltInRole]::Administrator)
}

# Local and domain / Entra ID user profiles from the ProfileList.
function Get-UserProfileList {
    $listKey = 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion\ProfileList'
    foreach ($p in Get-ChildItem -LiteralPath $listKey) {
        $sid = $p.PSChildName
        if ($sid -notmatch '^S-1-(5-21|12-1)-') { continue }
        $path = (Get-ItemProperty -LiteralPath $p.PSPath -ErrorAction SilentlyContinue).ProfileImagePath
        if (-not $path) { continue }
        $path = [Environment]::ExpandEnvironmentVariables($path)
        $user = Split-Path $path -Leaf
        try { $user = ([System.Security.Principal.SecurityIdentifier]$sid).Translate([System.Security.Principal.NTAccount]).Value } catch { }
        [pscustomobject]@{ Sid = $sid; User = $user; ProfilePath = $path }
    }
}

# Makes the user's hive available under HKU. Returns @{ Name; Loaded } or $null if unavailable.
# Loaded = $true means this script loaded it and must unload it.
function Mount-UserHive($UserProfile) {
    if ([Microsoft.Win32.Registry]::Users.GetSubKeyNames() -contains $UserProfile.Sid) {
        return [pscustomobject]@{ Name = $UserProfile.Sid; Loaded = $false }   # user is logged on
    }
    $dat = Join-Path $UserProfile.ProfilePath 'NTUSER.DAT'
    if (-not [System.IO.File]::Exists($dat)) {
        Write-Warning "$($UserProfile.User): no hive at $dat - registry store skipped."
        return $null
    }
    $name = "RemoveSCCerts_$($UserProfile.Sid)"
    $r = Invoke-Reg @('load', "HKU\$name", $dat)
    if ($r.ExitCode -ne 0) {
        Write-Warning "$($UserProfile.User): could not load $dat - registry store skipped. $($r.Output)"
        return $null
    }
    [pscustomobject]@{ Name = $name; Loaded = $true }
}

function Dismount-UserHive([string]$Name) {
    $r = $null
    for ($i = 0; $i -lt 5; $i++) {
        # Registry handles opened through .NET must be finalised before the hive can unload.
        [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        $r = Invoke-Reg @('unload', "HKU\$Name")
        if ($r.ExitCode -eq 0) { return }
        Start-Sleep -Milliseconds 500
    }
    Write-Warning "Could not unload HKU\$Name. $($r.Output)"
}

# Emits one entry per certificate in a user's CurrentUser\My physical stores (registry + roaming files).
function Get-OfflineStoreEntries($UserProfile, [string]$HiveName) {
    $appDataDirs = [System.Collections.Generic.HashSet[string]]::new([System.StringComparer]::OrdinalIgnoreCase)
    [void]$appDataDirs.Add((Join-Path $UserProfile.ProfilePath 'AppData\Roaming'))

    if ($HiveName) {
        # Redirected AppData, if any.
        $sf = [Microsoft.Win32.Registry]::Users.OpenSubKey("$HiveName\Software\Microsoft\Windows\CurrentVersion\Explorer\Shell Folders")
        if ($sf) {
            try { $ad = [string]$sf.GetValue('AppData'); if ($ad) { [void]$appDataDirs.Add($ad) } } finally { $sf.Close() }
        }

        $certsPath = "$HiveName\Software\Microsoft\SystemCertificates\My\Certificates"
        $key = [Microsoft.Win32.Registry]::Users.OpenSubKey($certsPath)
        if ($key) {
            try {
                foreach ($thumb in $key.GetSubKeyNames()) {
                    try {
                        $sub = $key.OpenSubKey($thumb)
                        try { $blob = [byte[]]$sub.GetValue('Blob') } finally { $sub.Close() }
                        $parsed = ConvertFrom-SerializedCert $blob
                        [pscustomobject]@{
                            User = $UserProfile.User; Cert = $parsed.Cert; HasPrivateKey = $parsed.HasKeyLink
                            Location = 'Registry'; Path = $certsPath; KeyName = $thumb
                        }
                    } catch { Write-Warning "$($UserProfile.User): could not read registry cert $thumb - $($_.Exception.Message)" }
                }
            } finally { $key.Close() }
        }
    }

    foreach ($dir in $appDataDirs) {
        $certDir = Join-Path $dir 'Microsoft\SystemCertificates\My\Certificates'
        try {
            if (-not (Test-Path -LiteralPath $certDir -PathType Container)) { continue }
            $files = @(Get-ChildItem -LiteralPath $certDir -File -Force)
        } catch { Write-Warning "$($UserProfile.User): could not read $certDir - $($_.Exception.Message)"; continue }
        foreach ($f in $files) {
            try {
                $parsed = ConvertFrom-SerializedCert ([System.IO.File]::ReadAllBytes($f.FullName))
                [pscustomobject]@{
                    User = $UserProfile.User; Cert = $parsed.Cert; HasPrivateKey = $parsed.HasKeyLink
                    Location = 'File'; Path = $f.FullName; KeyName = $null
                }
            } catch { Write-Warning "$($UserProfile.User): could not read cert file $($f.FullName) - $($_.Exception.Message)" }
        }
    }
}

# Deletes one store entry; throws on failure.
function Remove-StoreEntry($Entry, $Store) {
    switch ($Entry.Location) {
        'Store' {
            $Store.Remove($Entry.Cert)
        }
        'Registry' {
            $key = [Microsoft.Win32.Registry]::Users.OpenSubKey($Entry.Path, $true)
            if (-not $key) { throw "Registry key HKU\$($Entry.Path) not found." }
            try { $key.DeleteSubKeyTree($Entry.KeyName) } finally { $key.Close() }
        }
        'File' {
            # The caller has already run ShouldProcess; don't let -Confirm prompt a second time.
            Remove-Item -LiteralPath $Entry.Path -Force -ErrorAction Stop -Confirm:$false
        }
    }
}
#endregion

#region Gather certificates
$issuerNorm = @($IssuerDN | ForEach-Object { ConvertTo-NormalizedDN $_ })
# -Subject values containing "=" are full DNs; anything else is compared with the leaf CN.
$subjectDnNorm = @($Subject | Where-Object { $_ -match '=' } | ForEach-Object { ConvertTo-NormalizedDN $_ })
$subjectCns    = @($Subject | Where-Object { $_ -notmatch '=' })

$entries = [System.Collections.Generic.List[object]]::new()
$mountedHives = [System.Collections.Generic.List[string]]::new()
$store = $null
$failed = 0

try {
    if ($All) {
        if (-not (Test-IsElevated)) {
            throw '-All requires an elevated session (SYSTEM or a local administrator).'
        }
        foreach ($up in Get-UserProfileList) {
            $hive = Mount-UserHive $up
            if ($hive -and $hive.Loaded) { $mountedHives.Add($hive.Name) }
            foreach ($e in Get-OfflineStoreEntries $up $(if ($hive) { $hive.Name } else { $null })) { $entries.Add($e) }
        }
    } else {
        $store = [System.Security.Cryptography.X509Certificates.X509Store]::new('My', 'CurrentUser')
        $store.Open($(if ($WhatIfPreference) { 'ReadOnly' } else { 'ReadWrite' }))
        $me = [System.Security.Principal.WindowsIdentity]::GetCurrent().Name
        foreach ($c in $store.Certificates) {
            $entries.Add([pscustomobject]@{
                User = $me; Cert = $c; HasPrivateKey = $c.HasPrivateKey
                Location = 'Store'; Path = "Cert:\CurrentUser\My\$($c.Thumbprint)"; KeyName = $null
            })
        }
    }

    if ($entries.Count -eq 0) {
        Write-Warning 'No certificates found.'
    }

    Write-Verbose ("Filters | Issuer: {0} | TemplateOids: {1} | TemplateNames: {2} | SubjectUPN: {3} | Subject: {4}" -f
        $(if ($issuerNorm.Count) { $issuerNorm -join ' ; ' } else { '<any>' }),
        $(if ($TemplateOids.Count) { $TemplateOids -join ', ' } else { '<none>' }),
        $(if ($TemplateNames.Count) { $TemplateNames -join ', ' } else { '<none>' }),
        $(if ($SubjectUPN.Count) { $SubjectUPN -join ', ' } else { '<none>' }),
        $(if ($Subject.Count) { $Subject -join ' ; ' } else { '<none>' }))

    # Evaluate every cert once, recording which filter (if any) rejects it.
    $evaluated = foreach ($entry in $entries) {
        $cert  = $entry.Cert
        $notes = [System.Collections.Generic.List[string]]::new()
        $warn  = $null

        # 1. Issuer (optional)
        $issuerOk = ($issuerNorm.Count -eq 0) -or ($issuerNorm -contains (ConvertTo-NormalizedDN $cert.Issuer))

        # 2. Template: OID first, then name
        $tmpl     = Get-CertTemplateInfo $cert
        $nameHit  = $tmpl.Names | Where-Object { $TemplateNames -contains $_ } | Select-Object -First 1
        $oidHit   = [bool]($tmpl.Oid -and ($TemplateOids -contains $tmpl.Oid))
        $tmplOk   = $false
        if ($oidHit) {
            $tmplOk = $true
        } elseif ($nameHit) {
            $tmplOk = $true
            if ($TemplateOids.Count) {
                $oidText = if ($tmpl.Oid) { "its template OID $($tmpl.Oid) is not in -TemplateOids" } else { 'it has no template OID' }
                $notes.Add("template matched by name '$nameHit'; $oidText")
                $warn = "template matched by name '$nameHit', but $oidText. It may come from a different template with the same name."
            }
        }

        # 3. Subject: UPN first, then subject
        $upns      = @(Get-CertUpn $cert | Where-Object { Test-ValidUpn $_ })
        $subjNorm  = ConvertTo-NormalizedDN $cert.Subject
        $subjCn    = Get-SubjectCn $cert.Subject
        $subjHit   = ($subjectDnNorm -contains $subjNorm) -or ($subjCn -and ($subjectCns -contains $subjCn))
        $upnSkip   = $false
        if ($Subject.Count -eq 0 -and $SubjectUPN.Count -eq 0) {
            $subjectOk = $true
        } elseif ($SubjectUPN.Count -and $upns.Count) {
            # The certificate has a UPN: it decides, whatever -Subject says.
            $subjectOk = [bool]($upns | Where-Object { $SubjectUPN -contains $_ })
            if (-not $subjectOk -and $subjHit) {
                $upnSkip = $true
                $notes.Add("subject matched, but UPN $($upns -join ', ') is not in -SubjectUPN")
            }
        } elseif ($Subject.Count) {
            $subjectOk = $subjHit
            if ($subjectOk -and $SubjectUPN.Count) { $notes.Add('matched by subject; certificate has no UPN') }
        } else {
            $subjectOk = $false   # only -SubjectUPN given and the certificate has no UPN
        }

        $reason = if     (-not $issuerOk)  { 'Rejected: issuer mismatch' }
                  elseif (-not $tmplOk)    { 'Rejected: template mismatch' }
                  elseif ($upnSkip)        { 'Rejected: UPN mismatch' }
                  elseif (-not $subjectOk) { 'Rejected: subject mismatch' }
                  else                     { 'Included' }

        # Warn only about certificates that every other filter selected; for anything
        # already rejected the warning would be noise.
        $label = "$($entry.User): $($cert.Subject) [$($cert.Thumbprint)]"
        if ($upnSkip -and $issuerOk -and $tmplOk) {
            Write-Warning "$label NOT removed: subject matched -Subject, but its UPN $($upns -join ', ') is not in -SubjectUPN."
        }
        if ($warn -and $reason -eq 'Included') {
            Write-Warning "$label $warn"
        }

        $tmplLabel = if ($nameHit) { $nameHit } elseif ($tmpl.Names.Count) { $tmpl.Names -join ' | ' } else { '' }
        $noteText  = $notes -join '; '

        Write-Verbose ("{0}: {1} [{2}] | UPN: {3} | Issuer: {4} | Template: {5} | TemplateOid: {6} | NotAfter: {7} | {8}: {9} | {10}{11}" -f
            $entry.User, $cert.Subject, $cert.Thumbprint, ($upns -join ', '), $cert.Issuer, $tmplLabel, $tmpl.Oid,
            $cert.NotAfter, $entry.Location, $entry.Path, $reason, $(if ($noteText) { " ($noteText)" } else { '' }))

        [pscustomobject]@{
            User          = $entry.User
            Subject       = $cert.Subject
            UPN           = $upns -join ', '
            Issuer        = $cert.Issuer
            Template      = $tmplLabel
            TemplateOid   = $tmpl.Oid
            Thumbprint    = $cert.Thumbprint
            SerialNumber  = $cert.SerialNumber
            NotAfter      = $cert.NotAfter
            HasPrivateKey = $entry.HasPrivateKey
            Location      = $entry.Location
            Path          = $entry.Path
            IssuerMatch   = $issuerOk
            TemplateMatch = $tmplOk
            SubjectMatch  = $subjectOk
            Reason        = $reason
            Note          = $noteText
            Entry         = $entry
        }
    }
    #endregion

    #region Output / removal
    $included = @($evaluated | Where-Object Reason -eq 'Included')
    if ($included.Count -eq 0) {
        Write-Verbose 'No matching certificates found; nothing removed.'
        return
    }

    $skipped = 0
    $results = foreach ($r in $included) {
        # -WhatIf prints "What if: ..." here and returns $false; -Confirm prompts.
        if (-not $PSCmdlet.ShouldProcess("$($r.User): $($r.Subject) [$($r.Thumbprint)] in $($r.Location) $($r.Path)", 'Remove certificate')) {
            $skipped++
            continue
        }
        $status = 'Removed'
        try {
            Remove-StoreEntry $r.Entry $store
        } catch {
            $failed++
            $status = "Failed: $($_.Exception.Message)"
        }
        $r | Select-Object User, Subject, UPN, Template, TemplateOid, Thumbprint, SerialNumber, NotAfter, HasPrivateKey, Location, Path, Note,
            @{ Name = 'Status'; Expression = { $status } }
    }

    $results | Format-List
    $attempted = $included.Count - $skipped
    Write-Verbose ("Removed {0} of {1} matching certificate(s){2}." -f ($attempted - $failed), $included.Count,
        $(if ($skipped) { "; $skipped skipped by -WhatIf / -Confirm" } else { '' }))
    #endregion
} finally {
    if ($store) { $store.Close() }
    foreach ($h in $mountedHives) { Dismount-UserHive $h }
}

if ($failed -gt 0) { exit 1 }
