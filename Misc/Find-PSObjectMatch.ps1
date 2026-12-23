function Find-PSObjectMatch {
    <#
    .SYNOPSIS
        Searches a collection of objects for field/value matches.
    .DESCRIPTION
        Each key in -Criteria is a property name; each value is what to compare it to.
        Default comparison is -eq; with -Regex the values are treated as regex patterns (-match).
        Comparisons are case-insensitive unless -CaseSensitive is given.
        By default an object is returned if ANY key matches; use -All to require every key.
        Output: [pscustomobject] with Object, MatchedKeys, UnmatchedKeys.
    .EXAMPLE
        $people | Find-PSObjectMatch ([ordered]@{ Name = '^Al'; Dept = 'IT' }) -Regex -All
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory, Position = 0)]
        [System.Collections.Specialized.IOrderedDictionary]$Criteria,

        [Parameter(Mandatory, ValueFromPipeline, Position = 1)]
        [AllowNull()]
        [psobject[]]$InputObject,

        [switch]$Regex,
        [switch]$All,
        [switch]$CaseSensitive
    )
    begin {
        $keys = @($Criteria.Keys)
    }
    process {
        foreach ($item in $InputObject) {
            if ($null -eq $item) { continue }
            $matched   = [System.Collections.Generic.List[string]]::new()
            $unmatched = [System.Collections.Generic.List[string]]::new()

            foreach ($key in $keys) {
                $prop = $item.PSObject.Properties[$key]
                if (-not $prop) { $unmatched.Add($key); continue }

                $actual   = $prop.Value
                $expected = $Criteria[$key]

                # Compare scalars; for collection-valued properties, any element may match.
                $candidates = if ($actual -is [System.Collections.IEnumerable] -and $actual -isnot [string]) { @($actual) } else { , $actual }
                $hit = $false
                foreach ($c in $candidates) {
                    $hit = if ($Regex) {
                        if ($null -eq $c) { $false }
                        elseif ($CaseSensitive) { [string]$c -cmatch [string]$expected }
                        else                    { [string]$c -match  [string]$expected }
                    } else {
                        if ($CaseSensitive) { $c -ceq $expected } else { $c -eq $expected }
                    }
                    if ($hit) { break }
                }
                if ($hit) { $matched.Add($key) } else { $unmatched.Add($key) }
            }

            $ok = if ($All) { $unmatched.Count -eq 0 } else { $matched.Count -gt 0 }
            if ($ok) {
                [pscustomobject]@{
                    Object        = $item
                    MatchedKeys   = $matched.ToArray()
                    UnmatchedKeys = $unmatched.ToArray()
                }
            }
        }
    }
}
