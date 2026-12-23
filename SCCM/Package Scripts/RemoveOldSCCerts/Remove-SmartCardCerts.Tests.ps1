#Requires -Modules Pester
<#
    Pester tests for Remove-SmartCardCerts.ps1.

    Helper functions are loaded from the script's AST (so the script body does not run),
    and the main flow is exercised with the store / registry / hive functions mocked, so
    nothing on the machine is read or changed. Tests that need the Windows registry are
    skipped on other platforms.

    Run:  Invoke-Pester ./Remove-SmartCardCerts.Tests.ps1 -Output Detailed
#>

BeforeAll {
    $script:ScriptPath = Join-Path $PSScriptRoot 'Remove-SmartCardCerts.ps1'

    # Load every function defined in the script without running its body.
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($script:ScriptPath, [ref]$null, [ref]$null)
    $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false) |
        ForEach-Object { . ([scriptblock]::Create($_.Extent.Text)) }

    $script:CaIssuer = 'CN=CA-01, DC=constco, DC=com'
    $script:CaKey    = [System.Security.Cryptography.RSA]::Create(2048)

    # DER content bytes of a dotted OID (test-side encoder, independent of the script's decoder).
    function ConvertTo-TestOidBytes([string]$Oid) {
        $arcs = $Oid.Split('.') | ForEach-Object { [long]$_ }
        $bytes = [System.Collections.Generic.List[byte]]::new()
        $bytes.Add([byte]($arcs[0] * 40 + $arcs[1]))
        foreach ($arc in $arcs[2..($arcs.Count - 1)]) {
            $chunk = [System.Collections.Generic.List[byte]]::new()
            $chunk.Insert(0, [byte]($arc -band 0x7F))
            $arc = [long][math]::Floor($arc / 128)
            while ($arc -gt 0) { $chunk.Insert(0, [byte](($arc -band 0x7F) -bor 0x80)); $arc = [long][math]::Floor($arc / 128) }
            $bytes.AddRange($chunk)
        }
        , $bytes.ToArray()
    }

    # Builds a certificate signed by $Issuer carrying optional v2 (OID) and v1 (name) template
    # extensions and an optional Subject Alternative Name.
    # Uses only APIs present in .NET Framework 4.7.2+, so it runs in Windows PowerShell 5.1.
    function New-TestCert {
        param(
            [string]$Subject = 'CN=Test User',
            [string]$Issuer = $script:CaIssuer,
            [string]$TemplateOid,     # dotted OID, v2 extension 1.3.6.1.4.1.311.21.7
            [string]$TemplateName,    # v1 extension 1.3.6.1.4.1.311.20.2
            [string]$Upn,             # SAN otherName UPN
            [string]$Email,           # SAN rfc822Name, added before the UPN
            [string]$Dns              # SAN dNSName, added before the UPN
        )
        $key = [System.Security.Cryptography.RSA]::Create(2048)
        $req = [System.Security.Cryptography.X509Certificates.CertificateRequest]::new(
            $Subject, $key, [System.Security.Cryptography.HashAlgorithmName]::SHA256, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)

        if ($TemplateOid) {
            # SEQUENCE { OID templateID, INTEGER 100, INTEGER 3 }
            $oidBytes = ConvertTo-TestOidBytes $TemplateOid
            $body = [byte[]](@(0x06, $oidBytes.Length) + $oidBytes + @(0x02, 0x01, 100, 0x02, 0x01, 3))
            $req.CertificateExtensions.Add(
                [System.Security.Cryptography.X509Certificates.X509Extension]::new('1.3.6.1.4.1.311.21.7', [byte[]](@(0x30, $body.Length) + $body), $false))
        }
        if ($Upn -or $Email -or $Dns) {
            $san = [System.Security.Cryptography.X509Certificates.SubjectAlternativeNameBuilder]::new()
            if ($Dns)   { $san.AddDnsName($Dns) }
            if ($Email) { $san.AddEmailAddress($Email) }
            if ($Upn)   { $san.AddUserPrincipalName($Upn) }
            $req.CertificateExtensions.Add($san.Build())
        }
        if ($TemplateName) {
            $nm = [System.Text.Encoding]::BigEndianUnicode.GetBytes($TemplateName)
            $req.CertificateExtensions.Add(
                [System.Security.Cryptography.X509Certificates.X509Extension]::new('1.3.6.1.4.1.311.20.2', [byte[]](@(0x1E, $nm.Length) + $nm), $false))
        }

        $serial = [byte[]]::new(8)
        [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($serial)
        $serial[0] = $serial[0] -band 0x7F   # keep the serial positive
        $gen = [System.Security.Cryptography.X509Certificates.X509SignatureGenerator]::CreateForRSA(
            $script:CaKey, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
        $req.Create([System.Security.Cryptography.X509Certificates.X500DistinguishedName]::new($Issuer),
            $gen, [datetime]::Now.AddDays(-1), [datetime]::Now.AddDays(30), $serial)
    }

    # One serialized-store property: { UInt32 PropId; UInt32 1; UInt32 Length; Data }
    function New-SerializedProp([uint32]$Id, [byte[]]$Data) {
        [byte[]]([BitConverter]::GetBytes($Id) + [BitConverter]::GetBytes([uint32]1) +
                 [BitConverter]::GetBytes([uint32]$Data.Length) + $Data)
    }

    function New-SerializedCert($Cert, [switch]$WithKeyLink) {
        $bytes = New-SerializedProp 3 ([byte[]](1..20))                      # SHA1 hash prop
        if ($WithKeyLink) { $bytes += New-SerializedProp 2 ([byte[]](0..63)) } # key prov info
        [byte[]]($bytes + (New-SerializedProp 32 $Cert.RawData))              # the certificate
    }

    function New-Entry($Cert, [string]$User = 'DOM\alice', [string]$Location = 'Registry', [string]$Path = 'p') {
        [pscustomobject]@{
            User = $User; Cert = $Cert; HasPrivateKey = $true
            Location = $Location; Path = $Path; KeyName = $Cert.Thumbprint
        }
    }
}

Describe 'ConvertTo-NormalizedDN' {
    It 'ignores RDN order, spacing and case' {
        ConvertTo-NormalizedDN 'DC=com,dc=constco , CN = CA-01' |
            Should -Be (ConvertTo-NormalizedDN 'CN=CA-01, DC=constco, DC=com')
    }
    It 'treats ST= and S= as the same attribute' {
        ConvertTo-NormalizedDN 'CN=X, ST=MD' | Should -Be (ConvertTo-NormalizedDN 'CN=X, S=MD')
    }
    It 'does not split on commas inside quoted values' {
        ConvertTo-NormalizedDN 'CN="Doe, John", O=Org' | Should -Be 'cn="doe, john",o=org'
    }
    It 'distinguishes different issuers' {
        ConvertTo-NormalizedDN 'CN=CA-01, DC=constco, DC=com' |
            Should -Not -Be (ConvertTo-NormalizedDN 'CN=CA-02, DC=constco, DC=com')
    }
}

Describe 'DER helpers' {
    It 'Read-DerLength reads short-form lengths and advances one byte' {
        $pos = 0
        Read-DerLength ([byte[]](0x05)) ([ref]$pos) | Should -Be 5
        $pos | Should -Be 1
    }
    It 'Read-DerLength reads long-form lengths' {
        $pos = 0
        Read-DerLength ([byte[]](0x82, 0x01, 0x2C)) ([ref]$pos) | Should -Be 300
        $pos | Should -Be 3
    }
    It 'ConvertFrom-OidBytes decodes multi-byte arcs' {
        # 1.3.6.1.4.1.311.21.7
        ConvertFrom-OidBytes ([byte[]](0x2B, 6, 1, 4, 1, 0x82, 0x37, 0x15, 0x07)) | Should -Be '1.3.6.1.4.1.311.21.7'
    }
}

Describe 'Get-CertTemplateInfo' {
    It 'reads the template OID from a v2 template extension' {
        $info = Get-CertTemplateInfo (New-TestCert -TemplateOid '1.3.6.1.4.1.311.21.8.123.456')
        $info.Oid | Should -Be '1.3.6.1.4.1.311.21.8.123.456'
    }
    It 'reads the template name from a v1 template extension' {
        $info = Get-CertTemplateInfo (New-TestCert -TemplateName 'SmartcardLogon')
        $info.Oid | Should -BeNullOrEmpty
        $info.Names | Should -Contain 'SmartcardLogon'
    }
    It 'returns no OID or names for a cert without template extensions' {
        $info = Get-CertTemplateInfo (New-TestCert)
        $info.Oid | Should -BeNullOrEmpty
        $info.Names | Should -HaveCount 0
    }
}

Describe 'ConvertFrom-SerializedCert' {
    BeforeAll { $script:cert = New-TestCert -TemplateName 'SmartcardLogon' }

    It 'extracts the certificate and detects a private key link' {
        $p = ConvertFrom-SerializedCert (New-SerializedCert $cert -WithKeyLink)
        $p.Cert.Thumbprint | Should -Be $cert.Thumbprint
        $p.HasKeyLink | Should -BeTrue
    }
    It 'reports no key link when property 2 is absent' {
        (ConvertFrom-SerializedCert (New-SerializedCert $cert)).HasKeyLink | Should -BeFalse
    }
    It 'throws on data that holds no certificate' {
        { ConvertFrom-SerializedCert ([byte[]](1, 2, 3)) } | Should -Throw '*No certificate found*'
    }
    It 'throws on a truncated blob instead of reading past the end' {
        $blob = New-SerializedCert $cert
        { ConvertFrom-SerializedCert ([byte[]]$blob[0..100]) } | Should -Throw
    }
}

Describe 'Get-OfflineStoreEntries (roaming file store)' {
    BeforeAll {
        $script:certDir = Join-Path $TestDrive 'AppData/Roaming/Microsoft/SystemCertificates/My/Certificates'
        New-Item -ItemType Directory -Path $certDir -Force | Out-Null
        $script:good = New-TestCert -TemplateName 'SmartcardLogon'
        [System.IO.File]::WriteAllBytes((Join-Path $certDir $good.Thumbprint), (New-SerializedCert $good -WithKeyLink))
        [System.IO.File]::WriteAllBytes((Join-Path $certDir 'CORRUPT'), [byte[]](9, 9, 9))
        $script:up = [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1001'; User = 'DOM\alice'; ProfilePath = $TestDrive }
    }

    It 'returns valid certs from the file store and warns on unreadable files' {
        # Simple (non-advanced) function: capture the warning stream by redirection.
        $all = @(Get-OfflineStoreEntries $up $null 3>&1)
        $w = @($all | Where-Object { $_ -is [System.Management.Automation.WarningRecord] })
        $entries = @($all | Where-Object { $_ -isnot [System.Management.Automation.WarningRecord] })
        $entries | Should -HaveCount 1
        $entries[0].Cert.Thumbprint | Should -Be $good.Thumbprint
        $entries[0].Location | Should -Be 'File'
        $entries[0].User | Should -Be 'DOM\alice'
        $entries[0].HasPrivateKey | Should -BeTrue
        $w | Should -HaveCount 1
        "$w" | Should -BeLike '*CORRUPT*'
    }
    It 'returns nothing when the profile has no file store' {
        $empty = [pscustomobject]@{ Sid = 'S-1-5-21-9'; User = 'DOM\bob'; ProfilePath = (Join-Path $TestDrive 'nobody') }
        @(Get-OfflineStoreEntries $empty $null) | Should -HaveCount 0
    }
}

Describe 'Remove-StoreEntry' {
    It 'removes a Store entry through the X509Store' {
        $fakeStore = [pscustomobject]@{ Removed = $null }
        $fakeStore | Add-Member ScriptMethod Remove { param($c) $this.Removed = $c }
        $cert = New-TestCert
        Remove-StoreEntry ([pscustomobject]@{ Location = 'Store'; Cert = $cert }) $fakeStore
        $fakeStore.Removed.Thumbprint | Should -Be $cert.Thumbprint
    }
    It 'deletes a File entry' {
        $f = Join-Path $TestDrive 'certfile'
        Set-Content -LiteralPath $f -Value 'x'
        Remove-StoreEntry ([pscustomobject]@{ Location = 'File'; Path = $f }) $null
        Test-Path -LiteralPath $f | Should -BeFalse
    }
    It 'throws when a File entry is already gone' {
        { Remove-StoreEntry ([pscustomobject]@{ Location = 'File'; Path = (Join-Path $TestDrive 'missing') }) $null } |
            Should -Throw
    }
    # $IsWindows does not exist in Windows PowerShell 5.1, which only runs on Windows.
    It 'deletes a Registry entry' -Skip:(-not ($PSVersionTable.PSEdition -eq 'Desktop' -or $IsWindows)) {
        $sid  = [System.Security.Principal.WindowsIdentity]::GetCurrent().User.Value
        $base = "$sid\Software\PesterRemoveSCCertsTest"
        $k = [Microsoft.Win32.Registry]::Users.CreateSubKey("$base\ABCDEF"); $k.SetValue('Blob', [byte[]](1)); $k.Close()
        try {
            Remove-StoreEntry ([pscustomobject]@{ Location = 'Registry'; Path = $base; KeyName = 'ABCDEF' }) $null
            [Microsoft.Win32.Registry]::Users.OpenSubKey("$base\ABCDEF") | Should -BeNullOrEmpty
        } finally {
            [Microsoft.Win32.Registry]::Users.DeleteSubKeyTree($base, $false)
        }
    }
}

Describe 'Script main flow with -All (mocked)' {
    BeforeAll {
        $script:alice = [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1001'; User = 'DOM\alice'; ProfilePath = 'C:\Users\alice' }
        $script:bob   = [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1002'; User = 'DOM\bob';   ProfilePath = 'C:\Users\bob' }

        $script:match1   = New-TestCert -Subject 'CN=alice' -TemplateName 'SmartcardLogon'
        $script:match2   = New-TestCert -Subject 'CN=bob'   -TemplateName 'SmartcardLogon'
        $script:badIss   = New-TestCert -Subject 'CN=alice2' -Issuer 'CN=Other CA, DC=x' -TemplateName 'SmartcardLogon'
        $script:badTmpl  = New-TestCert -Subject 'CN=alice3' -TemplateName 'User'
        $script:oidOnly  = New-TestCert -Subject 'CN=bob2' -TemplateOid '1.3.6.1.4.1.311.21.8.9.9'

        $script:Params = @{ IssuerDN = 'DC=com, DC=constco, CN=CA-01'; TemplateNames = 'SmartcardLogon'; All = $true }
    }

    BeforeEach {
        $global:LASTEXITCODE = 0
        Mock Test-IsElevated { $true }
        Mock Write-Host { }
        Mock Write-Verbose { }
        Mock Get-UserProfileList { $alice; $bob }
        # alice is logged on (hive already present), bob's hive is loaded by the script
        Mock Mount-UserHive { [pscustomobject]@{ Name = $UserProfile.Sid; Loaded = $false } } -ParameterFilter { $UserProfile.Sid -eq $alice.Sid }
        Mock Mount-UserHive { [pscustomobject]@{ Name = "RemoveSCCerts_$($UserProfile.Sid)"; Loaded = $true } } -ParameterFilter { $UserProfile.Sid -eq $bob.Sid }
        Mock Dismount-UserHive { }
        Mock Get-OfflineStoreEntries {
            New-Entry $match1 'DOM\alice' 'Registry'
            New-Entry $badIss 'DOM\alice' 'Registry'
            New-Entry $badTmpl 'DOM\alice' 'File'
        } -ParameterFilter { $UserProfile.Sid -eq $alice.Sid }
        Mock Get-OfflineStoreEntries {
            New-Entry $match2 'DOM\bob' 'File'
            New-Entry $oidOnly 'DOM\bob' 'Registry'
        } -ParameterFilter { $UserProfile.Sid -eq $bob.Sid }
        Mock Remove-StoreEntry { }
    }

    It 'refuses to run without elevation and touches nothing' {
        Mock Test-IsElevated { $false }
        { & $ScriptPath @Params } | Should -Throw '*elevated*'
        Should -Invoke Get-UserProfileList -Times 0
        Should -Invoke Remove-StoreEntry -Times 0
    }

    It 'removes only certs matching both issuer and template, across all users' {
        $null = & $ScriptPath @Params
        Should -Invoke Remove-StoreEntry -Times 2 -Exactly
        Should -Invoke Remove-StoreEntry -Times 1 -Exactly -ParameterFilter { $Entry.Cert.Thumbprint -eq $match1.Thumbprint }
        Should -Invoke Remove-StoreEntry -Times 1 -Exactly -ParameterFilter { $Entry.Cert.Thumbprint -eq $match2.Thumbprint }
        $LASTEXITCODE | Should -Be 0
    }

    It 'matches on -TemplateOids as well as -TemplateNames' {
        $null = & $ScriptPath @Params -TemplateOids '1.3.6.1.4.1.311.21.8.9.9'
        Should -Invoke Remove-StoreEntry -Times 3 -Exactly
        Should -Invoke Remove-StoreEntry -Times 1 -Exactly -ParameterFilter { $Entry.Cert.Thumbprint -eq $oidOnly.Thumbprint }
    }

    It 'passes the hive name to the store reader and unloads only hives it loaded' {
        $null = & $ScriptPath @Params
        Should -Invoke Get-OfflineStoreEntries -Times 1 -Exactly -ParameterFilter { $HiveName -eq $alice.Sid }
        Should -Invoke Get-OfflineStoreEntries -Times 1 -Exactly -ParameterFilter { $HiveName -eq "RemoveSCCerts_$($bob.Sid)" }
        Should -Invoke Dismount-UserHive -Times 1 -Exactly
        Should -Invoke Dismount-UserHive -Times 1 -Exactly -ParameterFilter { $Name -eq "RemoveSCCerts_$($bob.Sid)" }
    }

    It 'still scans the file store when the hive cannot be loaded' {
        Mock Mount-UserHive { $null } -ParameterFilter { $UserProfile.Sid -eq $bob.Sid }
        $null = & $ScriptPath @Params
        Should -Invoke Get-OfflineStoreEntries -Times 1 -Exactly -ParameterFilter { $UserProfile.Sid -eq $bob.Sid -and -not $HiveName }
        Should -Invoke Dismount-UserHive -Times 0
        Should -Invoke Remove-StoreEntry -Times 1 -Exactly -ParameterFilter { $Entry.Cert.Thumbprint -eq $match2.Thumbprint }
    }

    It '-WhatIf removes nothing, and still unloads hives' {
        $out = & $ScriptPath @Params -WhatIf 6>&1 | Out-String
        Should -Invoke Remove-StoreEntry -Times 0
        Should -Invoke Dismount-UserHive -Times 1 -Exactly
        $out | Should -Not -BeLike '*Status*'
        Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like '*Removed 0 of 2*2 skipped by -WhatIf*' }
        $LASTEXITCODE | Should -Be 0
    }

    It '-Confirm:$false removes without prompting' {
        $null = & $ScriptPath @Params -Confirm:$false
        Should -Invoke Remove-StoreEntry -Times 2 -Exactly
    }

    It 'writes every cert and the filter result to the verbose stream' {
        $null = & $ScriptPath @Params -Verbose
        Should -Invoke Write-Verbose -Times 2 -Exactly -ParameterFilter { $Message -like '*| Included' }
        Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like "DOM\alice: CN=alice2 *| Rejected: issuer mismatch" }
        Should -Invoke Write-Verbose -Times 2 -Exactly -ParameterFilter { $Message -like '*| Rejected: template mismatch' }
        Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like 'Filters | Issuer: cn=ca-01,dc=com,dc=constco | TemplateOids: <none> | TemplateNames: SmartcardLogon | SubjectUPN: <none> | Subject: <none>' }
    }

    It 'continues after a failed removal and exits 1' {
        Mock Remove-StoreEntry { throw 'Access denied' } -ParameterFilter { $Entry.Cert.Thumbprint -eq $match1.Thumbprint }
        $out = & $ScriptPath @Params | Out-String
        Should -Invoke Remove-StoreEntry -Times 2 -Exactly
        $out | Should -BeLike '*Failed: Access denied*'
        $LASTEXITCODE | Should -Be 1
        Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -eq 'Removed 1 of 2 matching certificate(s).' }
    }

    It 'reports when nothing matches' {
        $null = & $ScriptPath -IssuerDN 'CN=Nobody' -TemplateNames 'SmartcardLogon' -All
        Should -Invoke Remove-StoreEntry -Times 0
        Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like 'No matching certificates found*' }
        $LASTEXITCODE | Should -Be 0
    }

    It 'unloads loaded hives even when a later step throws' {
        Mock Get-OfflineStoreEntries { throw 'disk error' } -ParameterFilter { $UserProfile.Sid -eq $bob.Sid }
        { & $ScriptPath @Params } | Should -Throw '*disk error*'
        Should -Invoke Dismount-UserHive -Times 1 -Exactly -ParameterFilter { $Name -eq "RemoveSCCerts_$($bob.Sid)" }
        Should -Invoke Remove-StoreEntry -Times 0
    }
}

Describe 'UPN and subject helpers' {
    It 'Get-CertUpn finds the UPN after other SAN entries' {
        $c = New-TestCert -Dns 'host.constco.com' -Email 'jane@constco.com' -Upn 'jdoe@constco.com'
        @(Get-CertUpn $c) | Should -Be @('jdoe@constco.com')
    }
    It 'Get-CertUpn returns nothing for a cert without a SAN' {
        @(Get-CertUpn (New-TestCert)) | Should -HaveCount 0
    }
    It 'Get-CertUpn returns nothing for a SAN without a UPN' {
        @(Get-CertUpn (New-TestCert -Email 'jane@constco.com' -Dns 'host.constco.com')) | Should -HaveCount 0
    }
    It 'Test-ValidUpn accepts <Upn>: <Expected>' -ForEach @(
        @{ Upn = 'jdoe@constco.com'; Expected = $true }
        @{ Upn = 'jdoe';             Expected = $false }
        @{ Upn = '@constco.com';     Expected = $false }
        @{ Upn = 'j doe@constco.com'; Expected = $false }
        @{ Upn = 'a@b@c';            Expected = $false }
        @{ Upn = '';                 Expected = $false }
    ) {
        Test-ValidUpn $Upn | Should -Be $Expected
    }
    It 'Get-SubjectCn returns the most specific CN, not CN=Users' {
        Get-SubjectCn 'CN=Jane Doe, CN=Users, DC=constco, DC=com' | Should -Be 'Jane Doe'
    }
    It 'Get-SubjectCn handles quoted CNs containing commas' {
        Get-SubjectCn 'CN="Doe, Jane", OU=Staff, DC=constco' | Should -Be 'Doe, Jane'
    }
    It 'Get-SubjectCn returns nothing when there is no CN' {
        Get-SubjectCn 'OU=Staff, DC=constco' | Should -BeNullOrEmpty
    }
}

Describe 'Subject, UPN and template filters (mocked)' {
    BeforeAll {
        $script:OidX = '1.3.6.1.4.1.311.21.8.1.2'     # the template's OID
        $script:OidY = '1.3.6.1.4.1.311.21.8.1.99'    # a different (e.g. re-created) template with the same name
        $script:Ca2  = 'CN=CA-02, DC=constco, DC=com'

        $script:jane      = New-TestCert -Subject 'CN=Jane Doe, OU=Staff, DC=constco, DC=com'   -TemplateOid $OidX -Upn 'jdoe@constco.com'
        $script:otherJane = New-TestCert -Subject 'CN=Jane Doe, OU=Faculty, DC=constco, DC=com' -TemplateOid $OidX -Upn 'jdoe2@constco.com'
        $script:bob       = New-TestCert -Subject 'CN=Bob Roe, CN=Users, DC=constco, DC=com'    -TemplateOid $OidX
        $script:recreated = New-TestCert -Subject 'CN=Jane Doe, OU=Staff, DC=constco, DC=com'   -TemplateOid $OidY -TemplateName 'JHSmartcard' -Upn 'jdoe@constco.com'
        $script:v1        = New-TestCert -Subject 'CN=Jane Doe, OU=Staff, DC=constco, DC=com'   -TemplateName 'JHSmartcard' -Upn 'jdoe@constco.com'
        $script:newCa     = New-TestCert -Subject 'CN=Jane Doe, OU=Staff, DC=constco, DC=com'   -Issuer $Ca2 -TemplateOid $OidX -Upn 'jdoe@constco.com'

        $script:Base = @{ IssuerDN = $CaIssuer; TemplateOids = $OidX; All = $true }

        # Thumbprints passed to Remove-StoreEntry in the current test, sorted.
        # The mock runs inside the script under test, where $script: is that script's
        # scope, so the calls are recorded in a global that AfterAll removes.
        function Get-RemovedThumbprint { @($global:RemoveSCCertsTestRemoved | Sort-Object) }
    }

    AfterAll {
        Remove-Variable -Name RemoveSCCertsTestRemoved -Scope Global -ErrorAction SilentlyContinue
    }

    BeforeEach {
        $global:LASTEXITCODE = 0
        $global:RemoveSCCertsTestRemoved = [System.Collections.Generic.List[string]]::new()
        Mock Test-IsElevated { $true }
        Mock Write-Host { }
        Mock Write-Verbose { }
        Mock Write-Warning { }
        Mock Get-UserProfileList { [pscustomobject]@{ Sid = 'S-1-5-21-1-2-3-1001'; User = 'DOM\alice'; ProfilePath = 'C:\Users\alice' } }
        Mock Mount-UserHive { [pscustomobject]@{ Name = $UserProfile.Sid; Loaded = $false } }
        Mock Dismount-UserHive { }
        Mock Get-OfflineStoreEntries {
            foreach ($c in $jane, $otherJane, $bob, $recreated, $v1, $newCa) { New-Entry $c 'DOM\alice' 'Registry' }
        }
        Mock Remove-StoreEntry { $global:RemoveSCCertsTestRemoved.Add($Entry.Cert.Thumbprint) }
    }

    Context 'parameter validation' {
        It 'requires a template filter' {
            { & $ScriptPath -IssuerDN $CaIssuer -SubjectUPN 'jdoe@constco.com' -All } | Should -Throw '*-TemplateNames and/or -TemplateOids*'
        }
        It 'requires an issuer, subject or UPN filter' {
            { & $ScriptPath -TemplateOids $OidX -All } | Should -Throw '*at least one of -IssuerDN, -Subject or -SubjectUPN*'
        }
        It 'treats blank values as not given' {
            { & $ScriptPath -TemplateOids $OidX -SubjectUPN '', '  ' -All } | Should -Throw '*at least one of*'
            Should -Invoke Remove-StoreEntry -Times 0
        }
    }

    Context '-SubjectUPN and -Subject' {
        It 'matches on UPN, case-insensitively' {
            $null = & $ScriptPath @Base -SubjectUPN 'JDOE@CONSTCO.COM'
            Get-RemovedThumbprint | Should -Be @($jane.Thumbprint)
        }
        It 'does not remove a cert whose UPN differs even when -Subject matches, and warns' {
            $null = & $ScriptPath @Base -SubjectUPN 'jdoe@constco.com' -Subject 'Jane Doe'
            Get-RemovedThumbprint | Should -Be @($jane.Thumbprint)
            Should -Invoke Write-Warning -Times 1 -Exactly
            Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter {
                $Message -like "*OU=Faculty*$($otherJane.Thumbprint)*NOT removed*jdoe2@constco.com*" }
            Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like "*$($otherJane.Thumbprint)*Rejected: UPN mismatch*" }
        }
        It 'falls back to -Subject for certs without a UPN' {
            $null = & $ScriptPath @Base -SubjectUPN 'jdoe@constco.com' -Subject 'Bob Roe'
            Get-RemovedThumbprint | Should -Be (@($jane.Thumbprint, $bob.Thumbprint) | Sort-Object)
            Should -Invoke Write-Warning -Times 0
            Should -Invoke Write-Verbose -Times 1 -Exactly -ParameterFilter { $Message -like "*$($bob.Thumbprint)*Included (matched by subject; certificate has no UPN)" }
        }
        It 'does not match a cert without a UPN when only -SubjectUPN is given' {
            $null = & $ScriptPath @Base -SubjectUPN 'bob@constco.com'
            Should -Invoke Remove-StoreEntry -Times 0
        }
        It 'matches a full subject DN regardless of order, spacing and case (UPN ignored without -SubjectUPN)' {
            $null = & $ScriptPath @Base -Subject 'dc=com,DC=constco , ou=faculty, CN=Jane Doe'
            Get-RemovedThumbprint | Should -Be @($otherJane.Thumbprint)
        }
        It 'compares a plain -Subject value with the most specific CN only' {
            $null = & $ScriptPath @Base -Subject 'Users'
            Should -Invoke Remove-StoreEntry -Times 0
        }
    }

    Context 'template OID first, then name' {
        It 'falls back to the name when the OID is missing or not listed, and warns for each' {
            $null = & $ScriptPath @Base -TemplateNames 'JHSmartcard' -SubjectUPN 'jdoe@constco.com'
            Get-RemovedThumbprint | Should -Be (@($jane.Thumbprint, $recreated.Thumbprint, $v1.Thumbprint) | Sort-Object)
            Should -Invoke Write-Warning -Times 2 -Exactly
            Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter {
                $Message -like "*$($recreated.Thumbprint)*matched by name 'JHSmartcard'*OID $OidY is not in -TemplateOids*" }
            Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter {
                $Message -like "*$($v1.Thumbprint)*matched by name 'JHSmartcard'*has no template OID*" }
        }
        It 'does not use names when only -TemplateOids is given' {
            $null = & $ScriptPath @Base -SubjectUPN 'jdoe@constco.com'
            Get-RemovedThumbprint | Should -Be @($jane.Thumbprint)
        }
        It 'matches by name without warnings when -TemplateOids is not given' {
            $null = & $ScriptPath -IssuerDN $CaIssuer -TemplateNames 'JHSmartcard' -SubjectUPN 'jdoe@constco.com' -All
            Get-RemovedThumbprint | Should -Be (@($recreated.Thumbprint, $v1.Thumbprint) | Sort-Object)
            Should -Invoke Write-Warning -Times 0
        }
        It 'does not warn about certs another filter already rejected' {
            $null = & $ScriptPath -IssuerDN $Ca2 -TemplateOids $OidX -TemplateNames 'JHSmartcard' -SubjectUPN 'jdoe@constco.com' -Subject 'Jane Doe' -All
            Get-RemovedThumbprint | Should -Be @($newCa.Thumbprint)
            Should -Invoke Write-Warning -Times 0
        }
    }

    Context 'optional -IssuerDN' {
        It 'matches every issuer and warns once' {
            $null = & $ScriptPath -TemplateOids $OidX -SubjectUPN 'jdoe@constco.com' -All
            Get-RemovedThumbprint | Should -Be (@($jane.Thumbprint, $newCa.Thumbprint) | Sort-Object)
            Should -Invoke Write-Warning -Times 1 -Exactly -ParameterFilter { $Message -like 'No -IssuerDN given*' }
        }
    }
}
