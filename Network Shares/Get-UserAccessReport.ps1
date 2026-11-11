<#
    .SYNOPSIS
    Returns all changed security permissions (ACL) for subfolders starting at given root folder.
    
	.DESCRIPTION
    Returns all changed security permissions (ACL) and owners for subfolders starting at given root folder. Can compile results into a CSV file. This may take a while to complete when run on a remote network share.
    
    .parameter Path
    The root folder to start the search from.

    .parameter OutFile
    The path to the output CSV file.

    .parameter SkipGroups
    An array of group names to skip when resolving group memberships. Default is a set of common groups that are often not useful to expand.

    .NOTES
	Created: 11-9-2026
    Author: Matt Carras (mcarras8)
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(Mandatory = $true)]
    [string]$OutFile,

    [Parameter(Mandatory = $false)]
    [string[]]$SkipGroups = @('Domain Users', 'Domain Computers', 'Authenticated Users', 'Cloud-ServerAdmins', 'Classrooms-Admins', 'Cloud-mfastorageadmins', 'USS-NetworkShare-Admins', 'USS-NetworkShare-ReadOnly'),
)

if (-not (Test-Path $Path)) {
    throw "Path '$Path' does not exist."
}
Import-Module ActiveDirectory

$sections = [System.Security.AccessControl.AccessControlSections]::Access
$sidType  = [System.Security.Principal.SecurityIdentifier]
$nameType = [System.Security.Principal.NTAccount]
$sidCache = @{}

# Replaces the "build identity -> users map" loop; $memberMap is now a lazy cache
$memberMap = @{}
# Skip these identities (e.g. built-in accounts, well-known groups)
$skip = '^(NT AUTHORITY|BUILTIN|NT SERVICE)\\|^CREATOR OWNER$|^Everyone$|^S-1-'
$skipGroupDnRx = '^(' + (($SkipGroups | ForEach-Object { [regex]::Escape($_) }) -join '|') + ')$'

# Optional: pin to a nearby DC (use "gc.contoso.com:3268" for forest-wide group data)
$server = $null
$adParams = if ($server) { @{ Server = $server } } else { @{} }

$userProps    = 'sAMAccountName','displayName','userAccountControl'
$directCache  = @{}   # groupDN -> @{ Users = list of user objects; Groups = list of child group DNs }
$expandCache  = @{}   # groupDN -> HashSet of user DNs (fully expanded)
$userCache    = @{}   # userDN  -> user object

function ConvertTo-LdapEscaped([string]$s) {
    $s -replace '\\','\5c' -replace '\*','\2a' -replace '\(','\28' -replace '\)','\29'
}

# One query per group: direct members only, users and groups, no computers
function Get-DirectMembers([string]$GroupDn) {
    if ($directCache.ContainsKey($GroupDn)) { return $directCache[$GroupDn] }

    $filter = "(&(memberOf=$(ConvertTo-LdapEscaped $GroupDn))" +
              "(|(objectClass=group)(&(objectCategory=person)(objectClass=user))))"
    $objs = Get-ADObject -LDAPFilter $filter -Properties $userProps @adParams

    $entry = @{ Users = [System.Collections.Generic.List[string]]::new()
                Groups = [System.Collections.Generic.List[string]]::new() }
    foreach ($o in $objs) {
        if ($o.ObjectClass -eq 'group') {
            $entry.Groups.Add($o.DistinguishedName)
        } else {
            $userCache[$o.DistinguishedName] = [PSCustomObject]@{
                SamAccountName = $o.sAMAccountName
                DisplayName    = $o.displayName
                Enabled        = -not ([int]$o.userAccountControl -band 2)
            }
            $entry.Users.Add($o.DistinguishedName)
        }
    }
    $directCache[$GroupDn] = $entry
    $entry
}

# Recursive expansion with memoization and cycle protection
function Get-NestedUserDns([string]$GroupDn, [System.Collections.Generic.HashSet[string]]$Visiting) {
    if ($expandCache.ContainsKey($GroupDn)) { return $expandCache[$GroupDn] }

    $set = [System.Collections.Generic.HashSet[string]]::new()
    if (-not $Visiting.Add($GroupDn)) { return $set }   # circular nesting

    $direct = Get-DirectMembers $GroupDn
    foreach ($u in $direct.Users) { [void]$set.Add($u) }
    foreach ($childDn in $direct.Groups) {
        if ($childDn -match '^CN=(Domain Users|Domain Computers|Authenticated Users),') { continue }
        foreach ($u in (Get-NestedUserDns $childDn $Visiting)) { [void]$set.Add($u) }
    }

    [void]$Visiting.Remove($GroupDn)
    $expandCache[$GroupDn] = $set
    $set
}

# Build the identity -> users map (same shape as before)
$identities = $results.Identity | Sort-Object -Unique | Where-Object { $_ -notmatch $skip }

$memberMap = @{}
$i = 0
foreach ($id in $identities) {
    $i++
    Write-Progress -Activity 'Expanding identities' -Status $id -PercentComplete (100 * $i / $identities.Count)
    $sam = $id.Split('\')[-1]

    if ($sam -match $skipGroupDnRx) { continue }

    $obj = Get-ADObject -LDAPFilter "(&(sAMAccountName=$(ConvertTo-LdapEscaped $sam))(|(objectClass=group)(&(objectCategory=person)(objectClass=user))))" `
                        -Properties $userProps @adParams

    if (-not $obj) {
        Write-Warning "Could not resolve $id (deleted account or other domain?)"
        continue
    }

    if ($obj.ObjectClass -eq 'group') {
        $dns = Get-NestedUserDns $obj.DistinguishedName ([System.Collections.Generic.HashSet[string]]::new())
        $memberMap[$id] = [PSCustomObject]@{ IsGroup = $true; Users = @($dns | ForEach-Object { $userCache[$_] }) }
    } else {
        $memberMap[$id] = [PSCustomObject]@{
            IsGroup = $false
            Users   = @([PSCustomObject]@{
                SamAccountName = $obj.sAMAccountName
                DisplayName    = $obj.displayName
                Enabled        = -not ([int]$obj.userAccountControl -band 2)
            })
        }
    }
}
Write-Progress -Activity 'Expanding identities' -Completed

function Get-IdentityUsers([string]$id) {
    if ($memberMap.ContainsKey($id)) { return $memberMap[$id] }
    $memberMap[$id] = $null                      # default for unresolved/skipped

    if ($id -match $skip) { return $null }
    $sam = $id.Split('\')[-1]
    if ($sam -in $skipGroupDnRx) { return $null }

    $obj = Get-ADObject -LDAPFilter "(&(sAMAccountName=$(ConvertTo-LdapEscaped $sam))(|(objectClass=group)(&(objectCategory=person)(objectClass=user))))" `
                        -Properties $userProps @adParams
    if (-not $obj) { Write-Warning "Could not resolve $id"; return $null }

    if ($obj.ObjectClass -eq 'group') {
        $dns = Get-NestedUserDns $obj.DistinguishedName ([System.Collections.Generic.HashSet[string]]::new())
        $memberMap[$id] = [PSCustomObject]@{ IsGroup = $true; Users = @($dns | ForEach-Object { $userCache[$_] }) }
    } else {
        $memberMap[$id] = [PSCustomObject]@{ IsGroup = $false; Users = @([PSCustomObject]@{
            SamAccountName = $obj.sAMAccountName
            DisplayName    = $obj.displayName
            Enabled        = -not ([int]$obj.userAccountControl -band 2) }) }
    }
    $memberMap[$id]
}

function Resolve-Sid($sid) {
    $key = $sid.Value
    if (-not $sidCache.ContainsKey($key)) {
        $sidCache[$key] = try { $sid.Translate($nameType).Value } catch { $key }
    }
    $sidCache[$key]
}

$results = [System.Collections.Generic.List[object]]::new()
$stack   = [System.Collections.Generic.Stack[string]]::new()
$stack.Push($Path)

while ($stack.Count -gt 0) {
    $current = $stack.Pop()
    $dir     = [System.IO.DirectoryInfo]::new($current)

    # Queue subfolders
    try {
        foreach ($sub in $dir.EnumerateDirectories()) { $stack.Push($sub.FullName) }
    } catch {
        Write-Warning "Can't enumerate $current : $($_.Exception.Message)"
    }

    # Read explicit rules only (include inherited ones for the root, like your original)
    try {
        if ($PSVersionTable.PSVersion.Major -le 6) {
            $acl   = $dir.GetAccessControl($sections)
        } else {
            $acl = [System.IO.FileSystemAclExtensions]::GetAccessControl($dir, $sections)
        }
        $rules = $acl.GetAccessRules($true, ($current -eq $Path), $sidType)
    } catch {
        Write-Warning "Can't read ACL on $current : $($_.Exception.Message)"
        continue
    }

    foreach ($rule in $rules) {
        $results.Add([PSCustomObject]@{
            Path        = $current
            Identity    = Resolve-Sid $rule.IdentityReference
            Type        = $rule.AccessControlType
            Permissions = $rule.FileSystemRights
            Inherited   = $rule.IsInherited
        })
    }
}

$results | Export-Csv $OutFile -NoTypeInformation