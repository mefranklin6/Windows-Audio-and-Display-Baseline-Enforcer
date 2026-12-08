<#
.SYNOPSIS
    Read-only Active Directory lookups for the orchestrator's AD OU target source.

.DESCRIPTION
    Uses ADSI (System.DirectoryServices), so RSAT is not required. Runs with the
    signed-in user's credentials against the computer's own domain.

    -Mode ListOus lists the OUs and containers directly under -SearchBase (or the
    domain root when -SearchBase is empty).

    -Mode Computers lists computer names under -SearchBase.

    The last stdout line is always one compressed JSON object with an "ok" field.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('ListOus', 'Computers')]
    [string]$Mode,

    [string]$SearchBase = '',

    [switch]$Recurse,

    [switch]$IncludeDisabled,

    [string]$NameFilter = ''
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

function Write-Result {
    param([System.Collections.IDictionary]$Result)
    $Result | ConvertTo-Json -Compress -Depth 6
}

function Test-DistinguishedName {
    param([string]$Value)
    # Every RDN must be TYPE=value; the last must be a DC component.
    return $Value -match '^(?:[A-Za-z][A-Za-z0-9-]*=(?:\\.|[^,\\])+,)*DC=(?:\\.|[^,\\])+$'
}

function ConvertTo-LdapFilterValue {
    # Escapes RFC 4515 special characters except '*', which is the user's wildcard.
    param([string]$Value)
    $builder = New-Object System.Text.StringBuilder
    foreach ($character in $Value.ToCharArray()) {
        switch ($character) {
            '\' { [void]$builder.Append('\5c') }
            '(' { [void]$builder.Append('\28') }
            ')' { [void]$builder.Append('\29') }
            ([char]0) { [void]$builder.Append('\00') }
            default { [void]$builder.Append($character) }
        }
    }
    return $builder.ToString()
}

function Get-FirstProperty {
    param($SearchResult, [string]$Name)
    $values = $SearchResult.Properties[$Name]
    if ($null -eq $values -or $values.Count -eq 0) { return '' }
    return [string]$values[0]
}

function Get-DomainName {
    param([string]$DistinguishedName)
    $parts = @()
    foreach ($match in [regex]::Matches($DistinguishedName, '(?i)DC=([^,]+)')) {
        $parts += $match.Groups[1].Value
    }
    return ($parts -join '.')
}

try {
    $SearchBase = $SearchBase.Trim()
    if ([string]::IsNullOrWhiteSpace($SearchBase)) {
        if ($Mode -eq 'Computers') {
            throw 'Choose an OU first.'
        }
        try {
            $rootDse = [adsi]'LDAP://RootDSE'
            $SearchBase = [string]$rootDse.Properties['defaultNamingContext'].Value
        }
        catch {
            throw "This PC could not reach a domain controller. Sign in with a domain account on a domain-joined PC. ($($_.Exception.Message))"
        }
        if ([string]::IsNullOrWhiteSpace($SearchBase)) {
            throw 'This PC could not find its Active Directory domain.'
        }
    }
    elseif (-not (Test-DistinguishedName $SearchBase)) {
        throw "'$SearchBase' is not a distinguished name, for example OU=Classrooms,DC=example,DC=edu."
    }

    $root = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$SearchBase")
    try {
        # Binding fails here, with a readable message, when the OU does not exist.
        [void]$root.RefreshCache(@('distinguishedName'))
    }
    catch {
        $inner = $_.Exception
        while ($null -ne $inner.InnerException) { $inner = $inner.InnerException }
        throw "Could not open '$SearchBase': $($inner.Message.Trim())"
    }

    $searcher = New-Object System.DirectoryServices.DirectorySearcher($root)
    $searcher.PageSize = 1000

    if ($Mode -eq 'ListOus') {
        $searcher.SearchScope = [System.DirectoryServices.SearchScope]::OneLevel
        $searcher.Filter = '(|(objectCategory=organizationalUnit)(objectCategory=container)(objectCategory=builtinDomain))'
        [void]$searcher.PropertiesToLoad.AddRange(@('distinguishedName', 'name', 'objectClass'))
        $children = @()
        $results = $searcher.FindAll()
        try {
            foreach ($item in $results) {
                $classes = @($item.Properties['objectclass'])
                $kind = if ($classes -contains 'organizationalUnit') { 'ou' } else { 'container' }
                $children += [ordered]@{
                    dn   = Get-FirstProperty $item 'distinguishedname'
                    name = Get-FirstProperty $item 'name'
                    kind = $kind
                }
            }
        }
        finally {
            $results.Dispose()
        }
        $sorted = @($children | Sort-Object -Property @{ Expression = { $_.kind -ne 'ou' } }, @{ Expression = { $_.name } })
        Write-Result ([ordered]@{
                ok       = $true
                domain   = Get-DomainName $SearchBase
                base     = $SearchBase
                children = $sorted
            })
        exit 0
    }

    $searcher.SearchScope = if ($Recurse) {
        [System.DirectoryServices.SearchScope]::Subtree
    }
    else {
        [System.DirectoryServices.SearchScope]::OneLevel
    }
    $nameClause = if ([string]::IsNullOrWhiteSpace($NameFilter)) {
        ''
    }
    else {
        "(name=$(ConvertTo-LdapFilterValue $NameFilter.Trim()))"
    }
    $searcher.Filter = "(&(objectCategory=computer)$nameClause)"
    [void]$searcher.PropertiesToLoad.AddRange(@('name', 'userAccountControl'))

    $computers = New-Object System.Collections.Generic.List[string]
    $disabledSkipped = 0
    $results = $searcher.FindAll()
    try {
        foreach ($item in $results) {
            $name = Get-FirstProperty $item 'name'
            if ([string]::IsNullOrWhiteSpace($name)) { continue }
            $flags = 0
            [void][int]::TryParse((Get-FirstProperty $item 'useraccountcontrol'), [ref]$flags)
            if ((-not $IncludeDisabled) -and (($flags -band 2) -ne 0)) {
                $disabledSkipped++
                continue
            }
            $computers.Add($name)
        }
    }
    finally {
        $results.Dispose()
    }

    Write-Result ([ordered]@{
            ok              = $true
            base            = $SearchBase
            computers       = @($computers | Sort-Object)
            disabledSkipped = $disabledSkipped
        })
    exit 0
}
catch {
    Write-Result ([ordered]@{
            ok    = $false
            error = $_.Exception.Message
        })
    exit 1
}
