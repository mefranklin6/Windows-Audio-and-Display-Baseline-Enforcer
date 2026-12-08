<#
.SYNOPSIS
    Read-only Microsoft Entra ID lookups for the orchestrator's Beta Entra ID
    target source.

.DESCRIPTION
    Requires the Microsoft.Graph.Authentication module, which this script never
    installs. Signs in with delegated, read-only scopes; the Graph SDK caches the
    token for the signed-in Windows user, so later runs normally do not prompt.

    -Mode ListGroups lists groups whose display name starts with -Search.

    -Mode Devices lists the display names of devices that are direct or nested
    members of the group -GroupId.

    The last stdout line is always one compressed JSON object with an "ok" field.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [ValidateSet('ListGroups', 'Devices')]
    [string]$Mode,

    [string]$Search = '',

    [string]$GroupId = '',

    [switch]$IncludeDisabled
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$graphRoot = 'https://graph.microsoft.com/v1.0'
$scopes = @('GroupMember.Read.All', 'Device.Read.All')

function Write-Result {
    param([System.Collections.IDictionary]$Result)
    $Result | ConvertTo-Json -Compress -Depth 6
}

function Get-GraphPage {
    param([string]$Uri)
    $items = @()
    $next = $Uri
    while (-not [string]::IsNullOrWhiteSpace($next)) {
        $response = Invoke-MgGraphRequest -Method GET -Uri $next -OutputType Hashtable
        if ($response.ContainsKey('value')) {
            $items += @($response['value'])
        }
        $next = if ($response.ContainsKey('@odata.nextLink')) { [string]$response['@odata.nextLink'] } else { '' }
    }
    return , $items
}

try {
    if ($Mode -eq 'Devices') {
        $parsedId = [guid]::Empty
        if (-not [guid]::TryParse($GroupId.Trim(), [ref]$parsedId)) {
            throw 'Choose an Entra ID group first.'
        }
        $GroupId = $parsedId.ToString()
    }

    if (-not (Get-Module -ListAvailable -Name 'Microsoft.Graph.Authentication')) {
        Write-Result ([ordered]@{
                ok    = $false
                code  = 'module_missing'
                error = 'The Microsoft.Graph.Authentication PowerShell module is not installed. Install it with: Install-Module Microsoft.Graph.Authentication -Scope CurrentUser'
            })
        exit 1
    }
    Import-Module Microsoft.Graph.Authentication

    $context = Get-MgContext
    $missingScope = $null -eq $context -or @($scopes | Where-Object { $context.Scopes -notcontains $_ }).Count -gt 0
    if ($missingScope) {
        Connect-MgGraph -Scopes $scopes -NoWelcome | Out-Null
    }

    if ($Mode -eq 'ListGroups') {
        $text = $Search.Trim().Replace("'", "''")
        $filter = [uri]::EscapeDataString("startswith(displayName,'$text')")
        $uri = if ([string]::IsNullOrWhiteSpace($text)) {
            "$graphRoot/groups?`$select=id,displayName,description&`$top=50&`$orderby=displayName"
        }
        else {
            "$graphRoot/groups?`$filter=$filter&`$select=id,displayName,description&`$top=50"
        }
        # A single page is enough for a picker; the user narrows with -Search.
        $response = Invoke-MgGraphRequest -Method GET -Uri $uri -OutputType Hashtable
        $groups = @()
        foreach ($group in @($response['value'])) {
            $groups += [ordered]@{
                id          = [string]$group['id']
                name        = [string]$group['displayName']
                description = [string]$group['description']
            }
        }
        Write-Result ([ordered]@{
                ok     = $true
                groups = @($groups | Sort-Object -Property { $_.name })
            })
        exit 0
    }

    $devices = Get-GraphPage "$graphRoot/groups/$GroupId/transitiveMembers/microsoft.graph.device?`$select=displayName,accountEnabled&`$top=999"
    $computers = New-Object System.Collections.Generic.List[string]
    $disabledSkipped = 0
    foreach ($device in $devices) {
        $name = [string]$device['displayName']
        if ([string]::IsNullOrWhiteSpace($name)) { continue }
        if ((-not $IncludeDisabled) -and ($device['accountEnabled'] -eq $false)) {
            $disabledSkipped++
            continue
        }
        $computers.Add($name)
    }
    Write-Result ([ordered]@{
            ok              = $true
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
