#Requires -Modules ActiveDirectory
<#
.SYNOPSIS
    Cached AD group-member / user queries on top of RSAT (ActiveDirectory module).

.DESCRIPTION
    Dot-source this file:   . .\ADQuery.ps1

    Get-CachedADGroupMember
        1. Tries Get-ADGroupMember -Recursive (fast for normal groups).
        2. If that fails (typically the ADWS 5000-object limit, "The size limit for
           this request was exceeded"), falls back to a level-by-level traversal that
           uses indexed (memberOf=<groupDN>) / (primaryGroupID=<RID>) lookups, batched
           into OR filters, with paged Get-ADObject.
        Groups that failed once are remembered so later calls skip straight to the
        fallback.

    Get-CachedADUser
        Batched lookup by sAMAccountName / UPN / DN with arbitrary -Properties.

    Both return the same flat, serialisable object shape and share the cache.
    Cache modes: Memory (session, default), Disk (CliXml with TTL, survives sessions), None.

.EXAMPLE
    Get-CachedADGroupMember 'Big Group' -Properties mail,department,title,manager -EnabledOnly |
        Export-Csv members.csv -NoTypeInformation

.EXAMPLE
    Get-CachedADGroupMember 'Domain Users' -Method Traversal -Cache Disk -CacheMinutes 240 -Verbose

.EXAMPLE
    'jdoe','asmith@contoso.com' | Get-CachedADUser -Properties mail,lastLogonTimestamp
#>

Set-StrictMode -Version 2.0

$script:ADCache     = @{}   # key -> @{ Time = [datetime]; Data = object[] }
$script:ADBigGroups = @{}   # group DN -> $true  (Get-ADGroupMember is known to fail)
$script:ADDiskDir   = Join-Path $(if ($env:LOCALAPPDATA) { $env:LOCALAPPDATA } else { [IO.Path]::GetTempPath() }) 'ADQueryCache'

# ---------------------------------------------------------------- helpers

function ConvertTo-LdapEscaped {
    <#
    .SYNOPSIS
        Escapes a string for safe use as a value in an LDAP search filter.
    .DESCRIPTION
        Applies RFC 4515 escaping to backslash, asterisk, parentheses and NUL. Backslash is
        replaced first so existing escapes are not doubled. Required for distinguished names,
        which commonly contain backslash-escaped commas.
    .PARAMETER Value
        The raw attribute value to escape.
    .EXAMPLE
        ConvertTo-LdapEscaped 'CN=Doe\, J (IT)'
        Returns CN=Doe\5c, J \28IT\29
    .OUTPUTS
        System.String
    #>
    param([string]$Value)
    # backslash first, so we don't double-escape
    $Value.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29').Replace([string][char]0, '\00')
}

function Get-ADCacheEntry {
    <#
    .SYNOPSIS
        Looks up a cache entry in memory, then optionally on disk.
    .DESCRIPTION
        Returns the stored entry (a hashtable with Time and Data) when it exists and is younger
        than the TTL, otherwise $null. A valid disk entry is promoted into the memory cache.
        Disk read failures are logged to the verbose stream and treated as a miss.
    .PARAMETER Key
        Cache key. For disk entries it is hashed (SHA-256) to build the file name.
    .PARAMETER Minutes
        Maximum age of an entry, in minutes.
    .PARAMETER Mode
        Memory, Disk or None. None always returns $null.
    .EXAMPLE
        $hit = Get-ADCacheEntry -Key 'GM|...' -Minutes 30 -Mode Disk
        if ($hit) { $hit.Data }
    .OUTPUTS
        System.Collections.Hashtable, or $null on a miss.
    #>
    param([string]$Key, [int]$Minutes, [string]$Mode)
    if ($Mode -eq 'None') { return $null }
    $e = $script:ADCache[$Key]
    if ($e -and ((Get-Date) - $e.Time).TotalMinutes -lt $Minutes) { return $e }
    if ($Mode -eq 'Disk') {
        $sha  = [Security.Cryptography.SHA256]::Create()
        $name = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Key))) -replace '-', '') + '.clixml'
        $file = Join-Path $script:ADDiskDir $name
        if ((Test-Path $file) -and ((Get-Date) - (Get-Item $file).LastWriteTime).TotalMinutes -lt $Minutes) {
            try {
                $stored = Import-Clixml -Path $file   # arrives as one array object; enumerate it
                $e = @{ Time = (Get-Item $file).LastWriteTime; Data = @($stored | ForEach-Object { $_ }) }
                $script:ADCache[$Key] = $e
                return $e
            } catch { Write-Verbose "Disk cache read failed: $_" }
        }
    }
    return $null
}

function Save-ADCacheEntry {
    <#
    .SYNOPSIS
        Stores query results in the memory cache and optionally on disk.
    .DESCRIPTION
        Writes the data to the session cache. In Disk mode it is also exported as CliXml to the
        cache folder (%LOCALAPPDATA%\ADQueryCache, or the temp path when that is unset). Disk
        write failures are logged to the verbose stream and do not stop the query.
    .PARAMETER Key
        Cache key.
    .PARAMETER Data
        The result objects to store.
    .PARAMETER Mode
        Memory, Disk or None. None stores nothing.
    .EXAMPLE
        Save-ADCacheEntry -Key 'k' -Data $results -Mode Disk
    .OUTPUTS
        None.
    #>
    param([string]$Key, [object[]]$Data, [string]$Mode)
    if ($Mode -eq 'None') { return }
    $script:ADCache[$Key] = @{ Time = Get-Date; Data = $Data }
    if ($Mode -eq 'Disk') {
        try {
            if (-not (Test-Path $script:ADDiskDir)) { $null = New-Item -ItemType Directory -Path $script:ADDiskDir -Force }
            $sha  = [Security.Cryptography.SHA256]::Create()
            $name = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Key))) -replace '-', '') + '.clixml'
            Export-Clixml -InputObject $Data -Path (Join-Path $script:ADDiskDir $name) -Depth 4
        } catch { Write-Verbose "Disk cache write failed: $_" }
    }
}

function Clear-ADQueryCache {
    <#
    .SYNOPSIS
        Empties the AD query cache.
    .DESCRIPTION
        Clears the in-memory result cache and the list of groups known to exceed the
        Get-ADGroupMember limit. With -IncludeDisk it also deletes the cached .clixml files.
    .PARAMETER IncludeDisk
        Also remove the on-disk cache files.
    .EXAMPLE
        Clear-ADQueryCache -IncludeDisk
    .OUTPUTS
        None.
    #>
    [CmdletBinding()] param([switch]$IncludeDisk)
    $script:ADCache.Clear()
    $script:ADBigGroups.Clear()
    if ($IncludeDisk -and (Test-Path $script:ADDiskDir)) { Remove-Item "$script:ADDiskDir\*.clixml" -Force }
}

# Normalise a Get-ADObject result into a flat, serialisable object.
function Format-ADResult {
    <#
    .SYNOPSIS
        Converts Get-ADObject results into a flat, serialisable object shape.
    .DESCRIPTION
        Emits Name, SamAccountName, DistinguishedName and ObjectClass, then any extra
        properties (duplicates ignored, case-insensitive). ObjectSid is always returned as a
        string, and Enabled is computed from userAccountControl when requested, so results can
        be cached to disk and look identical whichever query path produced them.
    .PARAMETER InputObject
        Objects returned by Get-ADObject.
    .PARAMETER Extra
        Additional property names to include.
    .PARAMETER WantEnabled
        Add a computed Enabled property.
    .EXAMPLE
        Format-ADResult -InputObject $rows -Extra mail,department -WantEnabled $true
    .OUTPUTS
        System.Management.Automation.PSCustomObject
    #>
    param([object[]]$InputObject, [string[]]$Extra, [bool]$WantEnabled)
    $seen = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
    $sel  = [Collections.Generic.List[object]]::new()
    foreach ($p in @('Name', 'SamAccountName', 'DistinguishedName', 'ObjectClass') + @($Extra)) {
        if ($p -and $seen.Add($p)) { $sel.Add($p) }
    }
    if ($seen.Add('ObjectSid')) { }   # always emitted below as string
    $sel.Add(@{ Name = 'ObjectSid'; Expression = { if ($_.objectSid) { $_.objectSid.Value } } })
    if ($WantEnabled -and $seen.Add('Enabled')) {
        $sel.Add(@{ Name = 'Enabled'; Expression = { -not ([int]$_.userAccountControl -band 2) } })
    }
    @($InputObject | Select-Object -Property $sel.ToArray())
}

function Get-ADAttrList {
    <#
    .SYNOPSIS
        Builds the attribute list to request from AD for a set of user-supplied properties.
    .DESCRIPTION
        Combines the attributes the script always needs (DN, name, class, SID, sAMAccountName,
        userAccountControl) with the caller's properties. 'Enabled' is not a real attribute, so
        it is removed from the list and reported through WantEnabled instead.
    .PARAMETER Properties
        Property names requested by the caller; may include 'Enabled'.
    .EXAMPLE
        Get-ADAttrList -Properties mail,Enabled
    .OUTPUTS
        PSCustomObject with Attrs (all attributes to request), Extra (caller attributes,
        without Enabled) and WantEnabled (bool).
    #>
    param([string[]]$Properties)
    $extra = @($Properties | Where-Object { $_ -and $_ -ne 'Enabled' })
    $attrs = @('distinguishedName', 'name', 'objectClass', 'objectSid', 'sAMAccountName', 'userAccountControl') + $extra
    [pscustomobject]@{
        Attrs       = $attrs | Select-Object -Unique
        Extra       = $extra
        WantEnabled = [bool]($Properties -contains 'Enabled')
    }
}

# Leaf filter fragments (user, optionally computer, optionally enabled only).
function Get-ADLeafFilter {
    <#
    .SYNOPSIS
        Returns the LDAP filter fragment that matches member objects (not groups).
    .DESCRIPTION
        Matches user objects, optionally computers, and optionally only enabled accounts. The
        enabled test is a plain bit-AND (1.2.840.113556.1.4.803) on userAccountControl, not the
        slow in-chain matching rule.
    .PARAMETER IncludeComputers
        Also match computer accounts.
    .PARAMETER EnabledOnly
        Exclude disabled accounts.
    .EXAMPLE
        Get-ADLeafFilter -IncludeComputers $false -EnabledOnly $true
    .OUTPUTS
        System.String
    #>
    param([bool]$IncludeComputers, [bool]$EnabledOnly)
    $leaf = '(&(objectCategory=person)(objectClass=user))'
    if ($IncludeComputers) { $leaf = "(|$leaf(objectCategory=computer))" }
    if ($EnabledOnly)      { $leaf = "(&$leaf(!(userAccountControl:1.2.840.113556.1.4.803:=2)))" }   # simple bit-AND, cheap
    $leaf
}

# ---------------------------------------------------------------- group members

function Get-ADGroupCacheKey {
    <#
    .SYNOPSIS
        Builds the cache key for one group's flattened membership.
    .DESCRIPTION
        The key covers everything that changes the result: server, group DN, the extra
        properties requested, and the -IncludeComputers / -EnabledOnly / Enabled options.
        The same key is used for the requested group and for nested groups cached as a
        by-product of a traversal, so a later direct query for a nested group hits.
    .PARAMETER Server
        Server name passed by the caller (may be empty).
    .PARAMETER DistinguishedName
        Group DN (case-insensitive).
    .PARAMETER Extra
        Extra property names requested (without Enabled).
    .PARAMETER IncludeComputers
        Whether computers are included.
    .PARAMETER EnabledOnly
        Whether only enabled accounts are returned.
    .PARAMETER WantEnabled
        Whether the computed Enabled property is requested.
    .OUTPUTS
        System.String
    #>
    param([string]$Server, [string]$DistinguishedName, [string[]]$Extra, [bool]$IncludeComputers, [bool]$EnabledOnly, [bool]$WantEnabled)
    $key = 'GM|{0}|{1}|{2}|{3}|{4}' -f $Server, $DistinguishedName.ToLowerInvariant(),
        (($Extra | Sort-Object { $_.ToLowerInvariant() }) -join ','), $IncludeComputers, $EnabledOnly
    if ($WantEnabled) { $key += '|E' }
    $key
}

function Initialize-ADMembershipGraph {
    <#
    .SYNOPSIS
        Creates an empty group-membership graph rooted at one group.
    .DESCRIPTION
        The graph records, for every group seen, its direct subgroups and direct leaf members
        (users / computers), so each nested group's recursive membership can be derived later.
        All lookups are case-insensitive on DN.
    .PARAMETER Group
        The root group object; needs DistinguishedName and objectSid.
    .OUTPUTS
        System.Collections.Hashtable with Visited, Subs, Leafs and RidToDn.
    #>
    param([object]$Group)
    $ci = [StringComparer]::OrdinalIgnoreCase
    $graph = @{
        Visited = [Collections.Generic.HashSet[string]]::new($ci)
        Subs    = [Collections.Generic.Dictionary[string, Collections.Generic.HashSet[string]]]::new($ci)
        Leafs   = [Collections.Generic.Dictionary[string, Collections.Generic.HashSet[string]]]::new($ci)
        RidToDn = @{}
    }
    $null = Add-ADGraphRow -Graph $graph -Row $Group
    $graph
}

function Add-ADGraphRow {
    <#
    .SYNOPSIS
        Adds one directory object to a membership graph, with its edges to known groups.
    .DESCRIPTION
        A group row registers the group (if new). Every row then gets an edge to each visited
        group it belongs to, found through its memberOf values and, for non-groups, its
        primaryGroupID. A row is returned again when each of its other groups is queried, so
        calling this for every returned row captures all edges. Missing memberOf /
        primaryGroupID properties are tolerated.
    .PARAMETER Graph
        Graph from Initialize-ADMembershipGraph.
    .PARAMETER Row
        A Get-ADObject result (needs DistinguishedName, ObjectClass; groups also objectSid).
    .OUTPUTS
        System.Boolean - $true when the row is a group not seen before (so it should be expanded).
    #>
    param([hashtable]$Graph, [object]$Row)
    $ci      = [StringComparer]::OrdinalIgnoreCase
    $rdn     = $Row.DistinguishedName
    $isGroup = $Row.ObjectClass -eq 'group'
    $isNew   = $false
    if ($isGroup -and $Graph.Visited.Add($rdn)) {
        $isNew = $true
        $Graph.Subs[$rdn]  = [Collections.Generic.HashSet[string]]::new($ci)
        $Graph.Leafs[$rdn] = [Collections.Generic.HashSet[string]]::new($ci)
        $sid = $Row.objectSid.Value
        $Graph.RidToDn[$sid.Substring($sid.LastIndexOf('-') + 1)] = $rdn
    }
    $parents = [Collections.Generic.List[string]]::new()
    $mo = $Row.PSObject.Properties['memberOf']
    if ($mo -and $mo.Value) { foreach ($m in @($mo.Value)) { if ($Graph.Visited.Contains($m)) { $parents.Add($m) } } }
    if (-not $isGroup) {
        $pg = $Row.PSObject.Properties['primaryGroupID']
        if ($pg -and $null -ne $pg.Value -and $Graph.RidToDn.ContainsKey("$($pg.Value)")) { $parents.Add($Graph.RidToDn["$($pg.Value)"]) }
    }
    foreach ($par in $parents) {
        if ($isGroup) { $null = $Graph.Subs[$par].Add($rdn) } else { $null = $Graph.Leafs[$par].Add($rdn) }
    }
    $isNew
}

function Find-ADNestedGroup {
    <#
    .SYNOPSIS
        Discovers all groups nested under the root group, using group-only queries.
    .DESCRIPTION
        Used when Get-ADGroupMember -Recursive succeeded (it returns users but hides the
        nesting). Walks level by level with batched (memberOf=<DN>) filters restricted to
        groups, so each query returns only group objects. Fills the graph's visited set and
        group-to-subgroup edges.
    .PARAMETER Graph
        Graph from Initialize-ADMembershipGraph.
    .PARAMETER Root
        The root group object.
    .PARAMETER BatchSize
        Groups per query.
    .PARAMETER Srv
        Splat table holding an optional Server.
    .OUTPUTS
        None.
    #>
    param([hashtable]$Graph, [object]$Root, [int]$BatchSize, [hashtable]$Srv)
    $queue = [Collections.Generic.Queue[object]]::new()
    $queue.Enqueue($Root)
    while ($queue.Count -gt 0) {
        $batch = [Collections.Generic.List[object]]::new()
        while ($batch.Count -lt $BatchSize -and $queue.Count -gt 0) { $batch.Add($queue.Dequeue()) }
        $terms = ($batch | ForEach-Object { "(memberOf=$(ConvertTo-LdapEscaped $_.DistinguishedName))" }) -join ''
        $rows  = Get-ADObject -LDAPFilter "(&(objectCategory=group)(|$terms))" `
                              -Properties 'distinguishedName', 'name', 'objectSid', 'memberOf' -ResultPageSize 1000 @Srv -ErrorAction Stop
        foreach ($r in $rows) { if (Add-ADGraphRow -Graph $Graph -Row $r) { $queue.Enqueue($r) } }
    }
}

function Save-ADNestedGroup {
    <#
    .SYNOPSIS
        Caches the recursive membership of every nested group in a graph.
    .DESCRIPTION
        For each group other than the root, the members are the leaves reachable from it
        through the subgroup edges (cycle-safe). Each is saved under the same key a direct
        query for that group would use.
    .PARAMETER Graph
        Completed graph.
    .PARAMETER RootDn
        DN of the requested group (already cached by the caller).
    .PARAMETER Output
        Formatted results of the root group; every reachable leaf must be among them.
    .PARAMETER KeyArgs
        Splat table for Get-ADGroupCacheKey (Server, Extra, IncludeComputers, EnabledOnly, WantEnabled).
    .PARAMETER Mode
        Cache mode.
    .OUTPUTS
        None.
    #>
    param([hashtable]$Graph, [string]$RootDn, [object[]]$Output, [hashtable]$KeyArgs, [string]$Mode)
    $fmt = @{}
    foreach ($o in $Output) { $fmt[$o.DistinguishedName] = $o }
    $nested = 0
    foreach ($gdn in @($Graph.Subs.Keys)) {
        if ($gdn -ieq $RootDn) { continue }
        $reach = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        $stack = [Collections.Generic.Stack[string]]::new()
        $stack.Push($gdn)
        while ($stack.Count -gt 0) {
            $x = $stack.Pop()
            if ($reach.Add($x)) { foreach ($sg in $Graph.Subs[$x]) { $stack.Push($sg) } }
        }
        $members = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
        foreach ($x in $reach) { foreach ($l in $Graph.Leafs[$x]) { $null = $members.Add($l) } }
        $nOut = @($members | ForEach-Object { $fmt[$_] } | Sort-Object SamAccountName)
        Save-ADCacheEntry -Key (Get-ADGroupCacheKey -DistinguishedName $gdn @KeyArgs) -Data $nOut -Mode $Mode
        $nested++
    }
    Write-Verbose "Cached $nested nested group(s) from $RootDn"
}

function Get-CachedADGroupMember {
    <#
    .SYNOPSIS
        Gets the recursive user members of one or more AD groups, with caching.
    .DESCRIPTION
        Tries Get-ADGroupMember -Recursive first. If it fails (typically the ADWS 5000-object
        limit on large groups) it falls back to a level-by-level traversal using batched,
        indexed memberOf / primaryGroupID LDAP queries; the in-chain OID 1.2.840.113556.1.4.1941
        is never used. Groups that failed once are remembered and go straight to the fallback.
        Results are flattened, de-duplicated, and cached (memory and/or disk). Requires the RSAT
        ActiveDirectory module.

        During the traversal, memberOf and primaryGroupID are also requested so that each nested
        group's own recursive membership can be rebuilt and cached under its own key. A later
        query for a nested group is then a cache hit. These two attributes are not returned
        unless named in -Properties. When Get-ADGroupMember -Recursive succeeds it hides the
        nesting, so the nested groups are found with extra group-only queries (batched per
        level) and the members are enriched with memberOf; if that discovery fails, the
        requested group is still returned and cached. With -Cache Disk, one file is written
        per nested group. -Cache None skips all of this.
    .PARAMETER Identity
        Group name, sAMAccountName, DN, SID or GUID. Accepts pipeline input, including objects
        with a DistinguishedName property.
    .PARAMETER Properties
        Extra attributes to return for each member (for example mail, department, manager).
        'Enabled' is supported and is computed from userAccountControl.
    .PARAMETER IncludeComputers
        Also return computer accounts. Default is users only.
    .PARAMETER EnabledOnly
        Return only enabled accounts (filtered server-side).
    .PARAMETER Method
        Auto (default) tries Get-ADGroupMember then falls back; GroupMember never falls back
        and rethrows its error; Traversal always uses the LDAP traversal.
    .PARAMETER Cache
        Memory (default), Disk (also persisted as CliXml), or None.
    .PARAMETER CacheMinutes
        Cache lifetime in minutes. Default 30.
    .PARAMETER BatchSize
        Number of groups OR-ed into one LDAP query in the traversal fallback (1-200,
        default 50).
    .PARAMETER Server
        Domain controller or domain to query.
    .EXAMPLE
        Get-CachedADGroupMember 'IT-Staff'
        Recursive members of IT-Staff with the default properties.
    .EXAMPLE
        Get-CachedADGroupMember 'Big Group' -Properties mail,department,title -EnabledOnly |
            Export-Csv members.csv -NoTypeInformation
    .EXAMPLE
        Get-CachedADGroupMember 'Domain Users' -Method Traversal -Cache Disk -CacheMinutes 240 -Verbose
        Force the fallback, keep results for four hours, and log the path taken and timings.
    .INPUTS
        System.String
    .OUTPUTS
        System.Management.Automation.PSCustomObject with Name, SamAccountName,
        DistinguishedName, ObjectClass, ObjectSid (string) plus any requested properties.
    .NOTES
        The fallback only sees members in the queried domain; use a Global Catalog server or
        -Method GroupMember for cross-domain members.
    .LINK
        Get-CachedADUser
    .LINK
        Clear-ADQueryCache
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseOutputTypeCorrectly', '', Justification = 'Arrays are enumerated to the pipeline; elements are pscustomobject.')]
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('DistinguishedName')]
        [string[]]$Identity,

        # Extra attributes beyond the defaults. 'Enabled' is supported (computed from userAccountControl).
        [string[]]$Properties,

        [switch]$IncludeComputers,
        [switch]$EnabledOnly,

        [ValidateSet('Auto', 'GroupMember', 'Traversal')]
        [string]$Method = 'Auto',

        [ValidateSet('Memory', 'Disk', 'None')]
        [string]$Cache = 'Memory',
        [int]$CacheMinutes = 30,

        # Groups (OR'd memberOf terms) per LDAP query in the fallback.
        [ValidateRange(1, 200)] [int]$BatchSize = 50,
        [string]$Server
    )
    begin {
        $srv = @{}; if ($Server) { $srv.Server = $Server }
        $p   = Get-ADAttrList $Properties
        $leaf = Get-ADLeafFilter $IncludeComputers.IsPresent $EnabledOnly.IsPresent
    }
    process {
        foreach ($id in $Identity) {
            try {
                $g = Get-ADGroup -Identity $id -Properties objectSid @srv -ErrorAction Stop
                $dn = $g.DistinguishedName

                $keyArgs = @{ Server = $Server; Extra = $p.Extra; IncludeComputers = $IncludeComputers.IsPresent
                              EnabledOnly = $EnabledOnly.IsPresent; WantEnabled = $p.WantEnabled }
                $key = Get-ADGroupCacheKey -DistinguishedName $dn @keyArgs

                $hit = Get-ADCacheEntry -Key $key -Minutes $CacheMinutes -Mode $Cache
                if ($hit) { Write-Verbose "Cache hit: $dn"; $hit.Data; continue }

                $result = $null
                $graph  = $null   # membership graph, when nesting is known (used to cache nested groups)
                $sw = [Diagnostics.Stopwatch]::StartNew()
                # memberOf / primaryGroupID let us rebuild who belongs to which group. They are dropped
                # by Format-ADResult unless the caller asked for them in -Properties.
                $wantGraph = $Cache -ne 'None'
                $tAttrs    = @($p.Attrs + 'memberOf', 'primaryGroupID' | Sort-Object -Unique)

                if ($Method -ne 'Traversal' -and -not ($Method -eq 'Auto' -and $script:ADBigGroups.ContainsKey($dn))) {
                    try {
                        Write-Verbose "Get-ADGroupMember -Recursive: $dn"
                        $raw  = @(Get-ADGroupMember -Identity $dn -Recursive @srv -ErrorAction Stop)
                        $want = if ($IncludeComputers) { 'user', 'computer' } else { 'user' }
                        $dns  = @($raw | Where-Object { $_.objectClass -in $want } |
                                  Select-Object -ExpandProperty distinguishedName -Unique)
                        # Enrich in batches (a per-object Get-ADUser would be one round trip each).
                        $enrichAttrs = if ($wantGraph) { $tAttrs } else { $p.Attrs }
                        $objs = [Collections.Generic.List[object]]::new()
                        for ($i = 0; $i -lt $dns.Count; $i += 100) {
                            $chunk = $dns[$i..([Math]::Min($i + 99, $dns.Count - 1))]
                            $terms = ($chunk | ForEach-Object { "(distinguishedName=$(ConvertTo-LdapEscaped $_))" }) -join ''
                            $objs.AddRange(@(Get-ADObject -LDAPFilter "(&$leaf(|$terms))" -Properties $enrichAttrs @srv -ErrorAction Stop))
                        }
                        $result = $objs
                    } catch {
                        if ($Method -eq 'GroupMember') { throw }
                        Write-Verbose "Get-ADGroupMember failed ($($_.Exception.Message)); using traversal fallback."
                        $script:ADBigGroups[$dn] = $true
                    }
                    if ($null -ne $result -and $wantGraph) {
                        # Get-ADGroupMember hides the nesting: find nested groups with cheap group-only queries.
                        # A failure here must not affect the requested group's result.
                        try {
                            $graph = Initialize-ADMembershipGraph -Group $g
                            Find-ADNestedGroup -Graph $graph -Root $g -BatchSize $BatchSize -Srv $srv
                            foreach ($r in $result) { $null = Add-ADGraphRow -Graph $graph -Row $r }
                        } catch {
                            Write-Verbose "Nested group discovery failed ($($_.Exception.Message)); nested groups will not be cached."
                            $graph = $null
                        }
                    }
                }

                if ($null -eq $result) {
                    Write-Verbose "Traversal fallback: $dn"
                    $graph   = Initialize-ADMembershipGraph -Group $g
                    $queue   = [Collections.Generic.Queue[object]]::new()
                    $queue.Enqueue($g)
                    $found   = @{}
                    $levelQ  = 0
                    while ($queue.Count -gt 0) {
                        $batch = [Collections.Generic.List[object]]::new()
                        while ($batch.Count -lt $BatchSize -and $queue.Count -gt 0) { $batch.Add($queue.Dequeue()) }
                        $terms = ($batch | ForEach-Object {
                            $rid = $_.objectSid.Value.Substring($_.objectSid.Value.LastIndexOf('-') + 1)
                            "(memberOf=$(ConvertTo-LdapEscaped $_.DistinguishedName))(primaryGroupID=$rid)"
                        }) -join ''
                        $levelQ++
                        $rows = Get-ADObject -LDAPFilter "(&(|(objectCategory=group)$leaf)(|$terms))" `
                                             -Properties $tAttrs -ResultPageSize 1000 @srv -ErrorAction Stop
                        foreach ($r in $rows) {
                            if ($r.ObjectClass -ne 'group') { $found[$r.DistinguishedName] = $r }
                            if (Add-ADGraphRow -Graph $graph -Row $r) { $queue.Enqueue($r) }   # new group; cycle-safe
                        }
                    }
                    Write-Verbose "Traversal: $($graph.Visited.Count) group(s), $levelQ quer(ies)"
                    $result = @($found.Values)   # the requested group's answer never depends on the graph
                }

                $out = @(Format-ADResult -InputObject $result -Extra $p.Extra -WantEnabled $p.WantEnabled |
                         Sort-Object SamAccountName)
                Write-Verbose ("{0}: {1} member(s) in {2:n1}s" -f $dn, $out.Count, $sw.Elapsed.TotalSeconds)
                Save-ADCacheEntry -Key $key -Data $out -Mode $Cache

                # Cache every nested group: its members are the leaves reachable from it in the graph.
                if ($graph -and $wantGraph) {
                    Save-ADNestedGroup -Graph $graph -RootDn $dn -Output $out -KeyArgs $keyArgs -Mode $Cache
                }
                $out
            } catch {
                # One clean error per failing group; never fall through with a null $g or cache partial data.
                $PSCmdlet.WriteError($_)
            }
        }
    }
}

# ---------------------------------------------------------------- users

function Get-CachedADUser {
    <#
    .SYNOPSIS
        Gets AD users by sAMAccountName, UPN or DN, with batching and caching.
    .DESCRIPTION
        Looks up many users in few queries (identities are OR-ed into batched LDAP filters) and
        returns any properties requested. Each identity is cached separately, so repeated or
        overlapping lookups only query AD for identities not already cached. Unresolved
        identities produce a warning. Requires the RSAT ActiveDirectory module.
    .PARAMETER Identity
        sAMAccountName, UserPrincipalName or DistinguishedName values. Accepts pipeline input,
        including Get-CachedADGroupMember output.
    .PARAMETER Properties
        Extra attributes to return. 'Enabled' is supported.
    .PARAMETER Cache
        Memory (default), Disk, or None.
    .PARAMETER CacheMinutes
        Cache lifetime in minutes. Default 30.
    .PARAMETER BatchSize
        Identities per LDAP query (1-100, default 50).
    .PARAMETER Server
        Domain controller or domain to query.
    .EXAMPLE
        Get-CachedADUser 'jdoe','asmith@contoso.com' -Properties mail,lastLogonTimestamp
    .EXAMPLE
        Get-CachedADGroupMember 'IT-Staff' | Get-CachedADUser -Properties manager,title
    .INPUTS
        System.String
    .OUTPUTS
        System.Management.Automation.PSCustomObject (same shape as Get-CachedADGroupMember,
        plus UserPrincipalName).
    .LINK
        Get-CachedADGroupMember
    #>
    [Diagnostics.CodeAnalysis.SuppressMessageAttribute('PSUseOutputTypeCorrectly', '', Justification = 'Arrays are enumerated to the pipeline; elements are pscustomobject.')]
    [CmdletBinding()]
    [OutputType([pscustomobject])]
    param(
        # sAMAccountName, UserPrincipalName or DistinguishedName. Accepts Get-CachedADGroupMember output via pipeline.
        [Parameter(Mandatory, Position = 0, ValueFromPipeline, ValueFromPipelineByPropertyName)]
        [Alias('DistinguishedName')]
        [string[]]$Identity,
        [string[]]$Properties,
        [ValidateSet('Memory', 'Disk', 'None')] [string]$Cache = 'Memory',
        [int]$CacheMinutes = 30,
        [ValidateRange(1, 100)] [int]$BatchSize = 50,
        [string]$Server
    )
    begin   { $all = [Collections.Generic.List[string]]::new() }
    process { foreach ($i in $Identity) { if ($i) { $all.Add($i) } } }
    end {
        $srv = @{}; if ($Server) { $srv.Server = $Server }
        $p   = Get-ADAttrList $Properties
        $sig = (($p.Extra | Sort-Object { $_.ToLowerInvariant() }) -join ',') + $(if ($p.WantEnabled) { '|E' })

        $misses = [Collections.Generic.List[string]]::new()
        foreach ($i in ($all | Select-Object -Unique)) {
            $hit = Get-ADCacheEntry -Key "U|$Server|$($i.ToLowerInvariant())|$sig" -Minutes $CacheMinutes -Mode $Cache
            if ($hit) { $hit.Data } else { $misses.Add($i) }
        }

        for ($b = 0; $b -lt $misses.Count; $b += $BatchSize) {
            $chunk = $misses[$b..([Math]::Min($b + $BatchSize - 1, $misses.Count - 1))]
            $terms = ($chunk | ForEach-Object {
                $e = ConvertTo-LdapEscaped $_
                "(sAMAccountName=$e)(userPrincipalName=$e)(distinguishedName=$e)"
            }) -join ''
            try {
                $found = @(Get-ADObject -LDAPFilter "(&(objectCategory=person)(objectClass=user)(|$terms))" `
                                        -Properties ($p.Attrs + 'userPrincipalName') -ResultPageSize 1000 @srv -ErrorAction Stop)
            } catch {
                $PSCmdlet.WriteError($_)   # skip this batch, cache nothing for it
                continue
            }
            $rows = @(Format-ADResult -WantEnabled $p.WantEnabled -Extra ($p.Extra + 'UserPrincipalName') -InputObject $found)
            foreach ($i in $chunk) {
                $m = @($rows | Where-Object {
                    $i -eq $_.SamAccountName -or $i -eq $_.DistinguishedName -or $i -eq $_.UserPrincipalName })
                if ($m.Count -eq 0) { Write-Warning "User not found: $i"; continue }
                Save-ADCacheEntry -Key "U|$Server|$($i.ToLowerInvariant())|$sig" -Data $m -Mode $Cache
                $m
            }
        }
    }
}
