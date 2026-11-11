<#
    .SYNOPSIS
    Returns all changed security permissions (ACL) for subfolders starting at given root folder.
    
	.DESCRIPTION
    Returns all changed security permissions (ACL) and owners for subfolders starting at given root folder. Can compile results into a CSV file. This may take a while to complete when run on a remote network share.
    
    .NOTES
	Created: 11-9-2026
    Author: mcarras8
#>
param(
    [Parameter(Mandatory = $true)]
    [string]$Path,

    [Parameter(Mandatory = $true)]
    [string]$OutFile
)

if (-not (Test-Path $Path)) {
    throw "Path '$Path' does not exist."
}

$sections = [System.Security.AccessControl.AccessControlSections]::Access
$sidType  = [System.Security.Principal.SecurityIdentifier]
$nameType = [System.Security.Principal.NTAccount]
$sidCache = @{}

# Replaces the "build identity -> users map" loop; $memberMap is now a lazy cache
$memberMap = @{}
# Skip these identities (e.g. built-in accounts, well-known groups)
$skip = '^(NT AUTHORITY|BUILTIN|NT SERVICE)\\|^CREATOR OWNER$|^Everyone$|^S-1-'
# Groups you don't want to expand (e.g. giant "everyone" groups)
$skipGroups = '^(Domain Users|Domain Computers|Authenticated Users|Cloud-ServerAdmins|Classrooms-Admins|Cloud-mfastorageadmins|USS-NetworkShare-Admins|USS-NetworkShare-ReadOnly)$'

function Get-IdentityUsers([string]$id) {
    if ($memberMap.ContainsKey($id)) { return $memberMap[$id] }
    $memberMap[$id] = $null                      # default for unresolved/skipped

    if ($id -match $skip) { return $null }
    $sam = $id.Split('\')[-1]
    if ($sam -match $skipGroups) { return $null }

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

function Get-AccessControl($path) {
    try {
        $acl = Get-Acl -Path $path
        return $acl
    } catch {
        Write-Error $_
        return $null
    }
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
        if ($PSVersionTable.PSVersion.Major -ge 7) {
            $acl = [System.IO.FileSystemAclExtensions]::GetAccessControl($dir, $sections)
        } else {
            $acl   = $dir.GetAccessControl($sections)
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