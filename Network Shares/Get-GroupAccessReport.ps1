<#
    .SYNOPSIS
    Returns all groups granting access at the given path and subfolders, and which users they effect.
    
	.DESCRIPTION
    Returns all groups granting access at the given path and subfolders, and which users they effect.
    
    .parameter Path
    The root folder to scan for access permissions.

    .parameter CSVUser
    The output CSV file for user access.

    .parameter CSVGroup
    The output CSV file for group access.

    .parameter FolderFilter
    Filter for which folders to include in the report. Options are:
    - Explicit: Only include folders with explicit ACLs (default)
    - Broken: Only include folders with broken inheritance
    - Either: Include folders with either explicit ACLs or broken inheritance

    .parameter SkipGroups
    An array of group names to skip when expanding group memberships. Default is a set of common groups that are often not useful to expand.

    .parameter IncludeBroad
    If set, include broad identities (like Everyone or Authenticated Users) in the group report

    .NOTES
	Created: 11-11-2026
    Author: Matt Carras (mcarras8)
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(Mandatory = $false)]
    [string]$CSVUser = '.\FolderAccess_ByUser.csv',

    [Parameter(Mandatory = $false)]
    [string]$CSVGroup = '.\FolderAccess_ByGroup.csv',

    [Parameter(Mandatory = $false)]
    [ValidateSet('Explicit','Broken','Either')]
    [string]$FolderFilter = 'Explicit',

    [Parameter(Mandatory = $false)]
    [string[]]$SkipGroups = @('Domain Users', 'Domain Computers', 'Authenticated Users', 'Cloud-ServerAdmins', 'Classrooms-Admins', 'Cloud-mfastorageadmins', 'USS-NetworkShare-Admins', 'USS-NetworkShare-ReadOnly'),

    [Parameter(Mandatory = $false)]
    [switch]$IncludeBroad
)

#Requires -Modules ActiveDirectory

# ============================== CONFIG ==============================
$adServer   = $null                                # e.g. 'dc01.contoso.com' or 'gc.contoso.com:3268'

# Groups treated as "everyone": listed in the group CSV but never expanded into users
$broadRx        = '^Everyone$|^NT AUTHORITY\\Authenticated Users$'

# Identities ignored entirely (system accounts, unresolved/orphaned SIDs)
$skipIdentityRx = '^(NT AUTHORITY|BUILTIN|NT SERVICE)\\|^CREATOR OWNER$|^S-1-'

$alwaysIncludeRoot = $true     # always report the scan root
# ====================================================================

Import-Module ActiveDirectory

$adParams      = if ($adServer) { @{ Server = $adServer } } else { @{} }
$userProps     = 'sAMAccountName', 'displayName', 'userAccountControl'
$skipGroupSet  = [System.Collections.Generic.HashSet[string]]::new([string[]]$SkipGroups, [System.StringComparer]::OrdinalIgnoreCase)
$skipGroupDnRx = '^CN=(' + (($SkipGroups | ForEach-Object { [regex]::Escape($_) }) -join '|') + '),'

$sections  = [System.Security.AccessControl.AccessControlSections]::Access
$sidType   = [System.Security.Principal.SecurityIdentifier]
$ntAccount = [System.Security.Principal.NTAccount]
$useExt    = $PSVersionTable.PSVersion.Major -ge 6   # PS7: GetAccessControl is an extension method

# Caches
$sidCache      = @{}   # SID string  -> DOMAIN\name
$userCache     = @{}   # user DN     -> user info
$directCache   = @{}   # group DN    -> direct members (users + child groups)
$expandCache   = @{}   # group DN    -> HashSet of nested user DNs
$identityCache = @{}   # DOMAIN\name -> identity info
$permCache     = @{}   # rights int  -> quoted CSV string

# ============================== HELPERS ==============================
function ConvertTo-LdapEscaped([string]$s) {
    $s -replace '\\', '\5c' -replace '\*', '\2a' -replace '\(', '\28' -replace '\)', '\29'
}

function ConvertTo-CsvField($v) {
    '"' + ([string]$v).Replace('"', '""') + '"'
}

function Resolve-Sid($sid) {
    $k = $sid.Value
    $n = $sidCache[$k]
    if ($null -eq $n) {
        $n = try { $sid.Translate($ntAccount).Value } catch { $k }
        $sidCache[$k] = $n
    }
    $n
}

function New-UserInfo($sam, $display, $uac) {
    $enabled = -not ([int]$uac -band 2)
    [PSCustomObject]@{
        Sam    = $sam
        # Pre-built CSV prefix: User,DisplayName,Enabled
        Prefix = (ConvertTo-CsvField $sam) + ',' + (ConvertTo-CsvField $display) + ',' + "$enabled"
    }
}

# One indexed query per group: direct members only (users and groups, no computers)
function Get-DirectMembers([string]$GroupDn) {
    if ($directCache.ContainsKey($GroupDn)) { return $directCache[$GroupDn] }

    $filter = "(&(memberOf=$(ConvertTo-LdapEscaped $GroupDn))" +
              "(|(objectClass=group)(&(objectCategory=person)(objectClass=user))))"
    $objs = Get-ADObject -LDAPFilter $filter -Properties $userProps @adParams

    $entry = @{
        Users  = [System.Collections.Generic.List[string]]::new()
        Groups = [System.Collections.Generic.List[string]]::new()
    }
    foreach ($o in $objs) {
        if ($o.ObjectClass -eq 'group') {
            $entry.Groups.Add($o.DistinguishedName)
        } else {
            $userCache[$o.DistinguishedName] = New-UserInfo $o.sAMAccountName $o.displayName $o.userAccountControl
            $entry.Users.Add($o.DistinguishedName)
        }
    }
    $directCache[$GroupDn] = $entry
    $entry
}

# Recursive nested expansion with memoization and cycle protection
function Get-NestedUserDns([string]$GroupDn, [System.Collections.Generic.HashSet[string]]$Visiting) {
    if ($expandCache.ContainsKey($GroupDn)) { return ,$expandCache[$GroupDn] }

    $set = [System.Collections.Generic.HashSet[string]]::new()
    if (-not $Visiting.Add($GroupDn)) { return ,$set }   # circular nesting

    $direct = Get-DirectMembers $GroupDn
    foreach ($u in $direct.Users) { [void]$set.Add($u) }
    foreach ($childDn in $direct.Groups) {
        if ($childDn -match $skipGroupDnRx) { continue }
        foreach ($u in (Get-NestedUserDns $childDn $Visiting)) { [void]$set.Add($u) }
    }

    [void]$Visiting.Remove($GroupDn)
    $expandCache[$GroupDn] = $set
    ,$set
}

# Kind = Group | User | Broad | Ignore | Unresolved   (cached per identity)
function Get-IdentityInfo([string]$id) {
    if ($identityCache.ContainsKey($id)) { return $identityCache[$id] }

    $info = [PSCustomObject]@{ Kind = 'Ignore'; Users = @() }
    $sam  = $id.Split('\')[-1]

    if ($id -match $broadRx -or $skipGroupSet.Contains($sam)) {
        $info.Kind = 'Broad'
    }
    elseif ($id -match $skipIdentityRx) {
        # leave as Ignore
    }
    else {
        $obj = Get-ADObject -LDAPFilter "(&(sAMAccountName=$(ConvertTo-LdapEscaped $sam))(|(objectClass=group)(&(objectCategory=person)(objectClass=user))))" `
                            -Properties $userProps @adParams | Select-Object -First 1
        if (-not $obj) {
            Write-Warning "Could not resolve '$id' (deleted account or other domain?)"
            $info.Kind = 'Unresolved'
        }
        elseif ($obj.ObjectClass -eq 'group') {
            $dns = Get-NestedUserDns $obj.DistinguishedName ([System.Collections.Generic.HashSet[string]]::new())
            $info.Kind  = 'Group'
            $info.Users = @($dns | ForEach-Object { $userCache[$_] })
        }
        else {
            $info.Kind  = 'User'
            $info.Users = @(New-UserInfo $obj.sAMAccountName $obj.displayName $obj.userAccountControl)
        }
    }
    $identityCache[$id] = $info
    $info
}

function Get-FolderAcl([System.IO.DirectoryInfo]$dir) {
    if ($useExt) { [System.IO.FileSystemAclExtensions]::GetAccessControl($dir, $sections) }
    else         { $dir.GetAccessControl($sections) }
}

# ============================== MAIN ==============================
$rootPath = $Path.TrimEnd('\')
$enc      = [System.Text.UTF8Encoding]::new($true)    # BOM so Excel reads it correctly
$userFile  = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CSVUser)
$groupFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($CSVGroup)

$uw = [System.IO.StreamWriter]::new($userFile,  $false, $enc)
$gw = [System.IO.StreamWriter]::new($groupFile, $false, $enc)
$sw = [System.Diagnostics.Stopwatch]::StartNew()

$folders = 0; $errors = 0; $userRows = 0; $groupRows = 0

try {
    $uw.WriteLine('User,DisplayName,Enabled,Folder,AccessType,Permission,FullPath,Groups,InheritanceBroken')
    $gw.WriteLine('Group,Folder,AccessType,Permission,FullPath,MemberCount,InheritanceBroken')

    $stack = [System.Collections.Generic.Stack[System.IO.DirectoryInfo]]::new()
    $stack.Push([System.IO.DirectoryInfo]::new($rootPath))
    $first = $true

    while ($stack.Count -gt 0) {
        $dir    = $stack.Pop()
        $isRoot = $first
        $first  = $false
        $folders++

        if ($folders % 100 -eq 0) {
            Write-Progress -Activity 'Scanning folders' -Status "$folders folders, $($stack.Count) queued, $userRows user rows" -CurrentOperation $dir.FullName
        }

        # Queue subfolders (skip junctions/symlinks to avoid loops and duplicate scans)
        try {
            foreach ($sub in $dir.EnumerateDirectories()) {
                if (-not ($sub.Attributes -band [System.IO.FileAttributes]::ReparsePoint)) { $stack.Push($sub) }
            }
        } catch {
            Write-Warning "Can't enumerate $($dir.FullName): $($_.Exception.Message)"; $errors++
        }

        try {
            $acl       = Get-FolderAcl $dir
            $protected = $acl.AreAccessRulesProtected
            $rules     = $acl.GetAccessRules($true, $isRoot, $sidType)
        } catch {
            Write-Warning "Can't read ACL on $($dir.FullName): $($_.Exception.Message)"; $errors++
            continue
        }

        # Folder filter
        $include = $isRoot -and $alwaysIncludeRoot
        if (-not $include) {
            $include = switch ($FolderFilter) {
                'Explicit' { $rules.Count -gt 0 }
                'Broken'   { $protected }
                default    { $protected -or $rules.Count -gt 0 }
            }
        }
        if (-not $include) { continue }

        # Merge rules per identity + Allow/Deny
        $entries = @{}
        foreach ($r in $rules) {
            $key = (Resolve-Sid $r.IdentityReference) + "`t" + $r.AccessControlType
            $entries[$key] = [int]$entries[$key] -bor [int]$r.FileSystemRights
        }
        if ($entries.Count -eq 0) { continue }

        $folderCsv = ConvertTo-CsvField $dir.Name
        $pathCsv   = ConvertTo-CsvField $dir.FullName
        $brokenCsv = if ($protected) { 'True' } else { 'False' }
        $agg       = @{}   # "sam<TAB>type" -> merged row for this folder

        foreach ($key in $entries.Keys) {
            $name, $type = $key.Split("`t")
            $info = Get-IdentityInfo $name
            if ($info.Kind -eq 'Ignore' -or $info.Kind -eq 'Unresolved') { continue }

            $rights = [int]$entries[$key]
            $perm   = $permCache[$rights]
            if ($null -eq $perm) {
                $perm = ConvertTo-CsvField ([System.Security.AccessControl.FileSystemRights]$rights)
                $permCache[$rights] = $perm
            }

            # Group CSV row (groups, plus broad entries like Everyone / Domain Users)
            if ($info.Kind -eq 'Group' -or ($info.Kind -ne 'User' -and $IncludeBroad)) {
                $members = if ($info.Kind -eq 'Group') { $info.Users.Count } else { 'All users' }
                $gw.WriteLine((ConvertTo-CsvField $name) + ',' + $folderCsv + ',' + $type + ',' + $perm + ',' + $pathCsv + ',' + (ConvertTo-CsvField $members) + ',' + $brokenCsv)
                $groupRows++
            }
            if ($info.Kind -eq 'Broad') { continue }

            # Accumulate users for this folder
            $via = if ($info.Kind -eq 'Group') { $name } else { 'direct' }
            foreach ($u in $info.Users) {
                $k = $u.Sam + "`t" + $type
                $a = $agg[$k]
                if ($null -eq $a) {
                    $agg[$k] = [PSCustomObject]@{ P = $u.Prefix; T = $type; R = $rights; V = $via }
                } else {
                    $a.R = $a.R -bor $rights
                    $a.V = $a.V + '; ' + $via
                }
            }
        }

        # Flush this folder's user rows
        foreach ($a in $agg.Values) {
            $perm = $permCache[[int]$a.R]
            if ($null -eq $perm) {
                $perm = ConvertTo-CsvField ([System.Security.AccessControl.FileSystemRights][int]$a.R)
                $permCache[[int]$a.R] = $perm
            }
            $uw.WriteLine($a.P + ',' + $folderCsv + ',' + $a.T + ',' + $perm + ',' + $pathCsv + ',' + (ConvertTo-CsvField $a.V) + ',' + $brokenCsv)
            $userRows++
        }
    }
}
finally {
    $uw.Dispose(); $gw.Dispose()
    Write-Progress -Activity 'Scanning folders' -Completed
}

Write-Host ("Done in {0:N1} min: {1} folders, {2} user rows, {3} group rows, {4} errors." -f $sw.Elapsed.TotalMinutes, $folders, $userRows, $groupRows, $errors)
Write-Host "User CSV:  $userFile"
Write-Host "Group CSV: $groupFile"