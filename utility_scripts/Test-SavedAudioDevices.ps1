[CmdletBinding()]
param(
    [Parameter()]
    [string]$TargetsPath,

    [Parameter()]
    [ValidateRange(1, 256)]
    [int]$ThrottleLimit = 32,

    [Parameter()]
    [ValidateNotNullOrEmpty()]
    [string]$SavedDevicePath = 'C:\ProgramData\CTS\audio_device_list.json'
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

if ([string]::IsNullOrWhiteSpace($TargetsPath)) {
    $TargetsPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'targets.txt'
}

$resolvedTargetsPath = (Resolve-Path -LiteralPath $TargetsPath -ErrorAction Stop).Path
$targets = @(
    Get-Content -LiteralPath $resolvedTargetsPath -ErrorAction Stop |
    ForEach-Object { $_.Trim() } |
    Where-Object { $_ -and -not $_.StartsWith('#') } |
    Sort-Object -Unique
)

if ($targets.Count -eq 0) {
    throw "No targets were found in '$resolvedTargetsPath'."
}

$inspection = {
    param([string]$ConfigurationPath)

    $ErrorActionPreference = 'Stop'
    $ProgressPreference = 'SilentlyContinue'

    function ConvertTo-StableAudioDeviceName {
        param([AllowEmptyString()][string]$Name)

        return (($Name.Trim()) -replace '\(\s*\d+\s*-\s+', '(')
    }

    function ConvertTo-AudioDeviceRecord {
        param($Device)

        [pscustomobject][ordered]@{
            Type                 = [string]$Device.Type
            Name                 = [string]$Device.Name
            ID                   = [string]$Device.ID
            Enabled              = [bool]$Device.Enabled
            Default              = [bool]$Device.Default
            DefaultCommunication = [bool]$Device.DefaultCommunication
        }
    }

    function Get-AudioDeviceKey {
        param($Device)

        return "$($Device.Type)`n$($Device.Name)`n$($Device.ID)"
    }

    function Resolve-LikeRecallScript {
        param(
            [object[]]$CurrentDevices,
            [string]$Type,
            [string]$SavedId,
            [string]$SavedName
        )

        $idMatch = $CurrentDevices | Where-Object {
            $_.Type -eq $Type -and $_.ID -eq $SavedId
        } | Select-Object -First 1
        if ($idMatch) {
            return [pscustomobject]@{
                MatchKind  = 'ExactId'
                Device     = $idMatch
                Candidates = @($idMatch)
            }
        }

        $nameMatch = $CurrentDevices | Where-Object {
            $_.Type -eq $Type -and $_.Name -eq $SavedName
        } | Select-Object -First 1
        if ($nameMatch) {
            return [pscustomobject]@{
                MatchKind  = 'ExactName'
                Device     = $nameMatch
                Candidates = @($nameMatch)
            }
        }

        $stableSavedName = ConvertTo-StableAudioDeviceName -Name $SavedName
        $stableMatches = @($CurrentDevices | Where-Object {
                $_.Type -eq $Type -and
                (ConvertTo-StableAudioDeviceName -Name ([string]$_.Name)) -eq $stableSavedName
            })

        if ($stableMatches.Count -eq 1) {
            return [pscustomobject]@{
                MatchKind  = 'UniqueStableName'
                Device     = $stableMatches[0]
                Candidates = $stableMatches
            }
        }

        [pscustomobject]@{
            MatchKind  = if ($stableMatches.Count -gt 1) { 'AmbiguousStableName' } else { 'NoMatch' }
            Device     = $null
            Candidates = $stableMatches
        }
    }

    try {
        if (-not (Test-Path -LiteralPath $ConfigurationPath -PathType Leaf)) {
            throw "Saved audio device file not found: $ConfigurationPath"
        }

        Import-Module AudioDeviceCmdlets -ErrorAction Stop

        $savedDocument = Get-Content -LiteralPath $ConfigurationPath -Raw -ErrorAction Stop |
            ConvertFrom-Json -ErrorAction Stop
        $currentDocument = @(Get-AudioDevice -List -ErrorAction Stop)

        # In this environment, an empty list indicates that the target is in
        # low power. Do not report configuration differences until it wakes.
        if ($currentDocument.Count -eq 0) {
            return [pscustomobject][ordered]@{
                ComputerName       = $env:COMPUTERNAME
                Success            = $true
                SkippedLowPower    = $true
                Error              = ''
                Saved              = @()
                Current            = @()
                IdentityDifferences = @()
                StateDifferences   = @()
                DefaultDifferences = @()
            }
        }

        $savedDevices = @($savedDocument | ForEach-Object { ConvertTo-AudioDeviceRecord -Device $_ })
        $currentDevices = @($currentDocument | ForEach-Object { ConvertTo-AudioDeviceRecord -Device $_ })

        $matchedCurrentKeys = @{}
        $identityDifferences = @(
            foreach ($savedDevice in $savedDevices) {
                $exactMatch = $currentDevices | Where-Object {
                    $_.Type -eq $savedDevice.Type -and
                    $_.Name -eq $savedDevice.Name -and
                    $_.ID -eq $savedDevice.ID
                } | Select-Object -First 1
                if ($exactMatch) {
                    $matchedCurrentKeys[(Get-AudioDeviceKey -Device $exactMatch)] = $true
                    continue
                }

                $resolution = Resolve-LikeRecallScript -CurrentDevices $currentDevices `
                    -Type $savedDevice.Type -SavedId $savedDevice.ID -SavedName $savedDevice.Name
                if ($resolution.Device) {
                    $matchedCurrentKeys[(Get-AudioDeviceKey -Device $resolution.Device)] = $true
                }

                [pscustomobject][ordered]@{
                    Direction       = 'SavedOnly'
                    Saved           = $savedDevice
                    Current         = $resolution.Device
                    MatchKind       = $resolution.MatchKind
                    Candidates      = @($resolution.Candidates)
                    IsDefaultTarget = [bool]($savedDevice.Default -or $savedDevice.DefaultCommunication)
                }
            }

            foreach ($currentDevice in $currentDevices) {
                if (-not $matchedCurrentKeys.ContainsKey((Get-AudioDeviceKey -Device $currentDevice))) {
                    [pscustomobject][ordered]@{
                        Direction       = 'CurrentOnly'
                        Saved           = $null
                        Current         = $currentDevice
                        MatchKind       = 'NotInSavedFile'
                        Candidates      = @()
                        IsDefaultTarget = $false
                    }
                }
            }
        )

        $stateDifferences = @(
            foreach ($savedDevice in $savedDevices) {
                $currentDevice = $currentDevices | Where-Object {
                    $_.Type -eq $savedDevice.Type -and
                    $_.Name -eq $savedDevice.Name -and
                    $_.ID -eq $savedDevice.ID
                } | Select-Object -First 1

                if ($currentDevice -and $currentDevice.Enabled -ne $savedDevice.Enabled) {
                    [pscustomobject][ordered]@{
                        Saved    = $savedDevice
                        Current  = $currentDevice
                        Property = 'Enabled'
                    }
                }
            }
        )

        $defaultDifferences = @(
            foreach ($type in @('Playback', 'Recording')) {
                foreach ($role in @('Default', 'DefaultCommunication')) {
                    $savedTargets = @($savedDevices | Where-Object {
                            $_.Type -eq $type -and [bool]$_.$role
                        })
                    $currentTargets = @($currentDevices | Where-Object {
                            $_.Type -eq $type -and [bool]$_.$role
                        })
                    if ($savedTargets.Count -eq 0 -and $currentTargets.Count -eq 0) {
                        continue
                    }

                    $resolutions = @(
                        foreach ($savedTarget in $savedTargets) {
                            Resolve-LikeRecallScript -CurrentDevices $currentDevices `
                                -Type $savedTarget.Type -SavedId $savedTarget.ID -SavedName $savedTarget.Name
                        }
                    )

                    # Compare the current selections with the endpoints that
                    # recall would actually resolve, rather than treating a
                    # changed Windows name/ID as a different default by itself.
                    $allSavedTargetsResolve = ($savedTargets.Count -gt 0 -and
                        @($resolutions | Where-Object { $null -eq $_.Device }).Count -eq 0)
                    $resolvedKeys = @($resolutions | Where-Object { $_.Device } |
                        ForEach-Object { Get-AudioDeviceKey -Device $_.Device } | Sort-Object)
                    $currentKeys = @($currentTargets |
                        ForEach-Object { Get-AudioDeviceKey -Device $_ } | Sort-Object)
                    if ($allSavedTargetsResolve -and
                        ($resolvedKeys -join "`0") -eq ($currentKeys -join "`0")) {
                        continue
                    }

                    [pscustomobject][ordered]@{
                        Type             = $type
                        Role             = $role
                        Saved            = $savedTargets
                        Current          = $currentTargets
                        Resolutions      = $resolutions
                        RecallCanResolve = $allSavedTargetsResolve
                    }
                }
            }
        )

        [pscustomobject][ordered]@{
            ComputerName        = $env:COMPUTERNAME
            Success             = $true
            SkippedLowPower     = $false
            Error               = ''
            Saved               = $savedDevices
            Current             = $currentDevices
            IdentityDifferences = $identityDifferences
            StateDifferences    = $stateDifferences
            DefaultDifferences  = $defaultDifferences
        }
    }
    catch {
        [pscustomobject][ordered]@{
            ComputerName        = $env:COMPUTERNAME
            Success             = $false
            SkippedLowPower     = $false
            Error               = $_.Exception.Message
            Saved               = @()
            Current             = @()
            IdentityDifferences = @()
            StateDifferences    = @()
            DefaultDifferences  = @()
        }
    }
}

function Format-Device {
    param(
        [Parameter(Mandatory)]$Device,
        [string]$Indent = '  '
    )

    $flags = @(
        if ([bool]$Device.Enabled) { 'enabled' }
        if ([bool]$Device.Default) { 'default' }
        if ([bool]$Device.DefaultCommunication) { 'communications default' }
    )
    $flagText = if ($flags.Count -gt 0) { ' [' + ($flags -join ', ') + ']' } else { '' }
    Write-Host "$Indent[$($Device.Type)] $($Device.Name)$flagText"
    Write-Host "$Indent  ID: $($Device.ID)"
}

function Get-RecallAssessment {
    param($Difference)

    if ($Difference.Direction -eq 'CurrentOnly') {
        return 'NO - recall does not remove currently available endpoints or add them to the saved file.'
    }
    if (-not $Difference.IsDefaultTarget) {
        return 'NO - recall only resolves endpoints that have a saved default role.'
    }

    switch ($Difference.MatchKind) {
        'ExactId'             { 'YES (existing behavior) - the endpoint is found by its saved ID.' }
        'ExactName'           { 'YES (existing behavior) - the endpoint is found by its exact saved name.' }
        'UniqueStableName'    { 'YES (new change) - the unique stable-name fallback finds this re-enumerated endpoint.' }
        'AmbiguousStableName' { 'NO - the stable name matches multiple endpoints, so recall refuses to guess.' }
        default               { 'NO - none of recall''s ID, exact-name, or stable-name matches finds this endpoint.' }
    }
}

function Write-DeviceCollection {
    param([object[]]$Devices, [string]$EmptyText = '(none)')

    if (@($Devices).Count -eq 0) {
        Write-Host "    $EmptyText"
        return
    }
    foreach ($device in @($Devices)) {
        Format-Device -Device $device -Indent '    '
    }
}

function Write-InspectionResult {
    param([string]$Target, $Result)

    if (-not $Result.Success) {
        Write-Host ''
        Write-Host "=== $Target ==="
        Write-Host "ERROR: $($Result.Error)" -ForegroundColor Red
        return
    }
    if ($Result.SkippedLowPower) {
        return
    }

    $identityDifferences = @($Result.IdentityDifferences)
    $stateDifferences = @($Result.StateDifferences)
    $defaultDifferences = @($Result.DefaultDifferences)
    $differenceCount = $identityDifferences.Count + $stateDifferences.Count + $defaultDifferences.Count

    Write-Host ''
    Write-Host "=== $Target ==="
    if ($differenceCount -eq 0) {
        Write-Host "OK: The saved and current audio configurations match ($(@($Result.Saved).Count) devices)." -ForegroundColor Green
        return
    }

    Write-Host "DIFFERENCES FOUND: $differenceCount" -ForegroundColor Yellow

    if ($identityDifferences.Count -gt 0) {
        Write-Host ''
        Write-Host 'Device-list differences:'
        foreach ($difference in $identityDifferences) {
            if ($difference.Direction -eq 'SavedOnly') {
                Write-Host '  Saved device has no exact current Type+Name+ID match:' -ForegroundColor Yellow
                Format-Device -Device $difference.Saved -Indent '    '
                if ($difference.Current) {
                    Write-Host "    Recall would match this current device via $($difference.MatchKind):" -ForegroundColor Cyan
                    Format-Device -Device $difference.Current -Indent '      '
                }
                elseif (@($difference.Candidates).Count -gt 0) {
                    Write-Host '    Ambiguous stable-name candidates:' -ForegroundColor DarkYellow
                    Write-DeviceCollection -Devices @($difference.Candidates)
                }
            }
            else {
                Write-Host '  Current device is not present exactly in the saved file:' -ForegroundColor Yellow
                Format-Device -Device $difference.Current -Indent '    '
            }
            Write-Host "    Recall impact: $(Get-RecallAssessment -Difference $difference)"
            if ($difference.Direction -eq 'SavedOnly' -and $difference.IsDefaultTarget -and $difference.Current) {
                Write-Host '    Note: recall restores the default role; it does not rewrite the saved Name or ID.'
            }
        }
    }

    if ($stateDifferences.Count -gt 0) {
        Write-Host ''
        Write-Host 'Enabled-state differences:'
        foreach ($difference in $stateDifferences) {
            Format-Device -Device $difference.Saved -Indent '  Saved:   '
            Format-Device -Device $difference.Current -Indent '  Current: '
            Write-Host '    Recall impact: NO - recall does not enable or disable endpoints.'
        }
    }

    if ($defaultDifferences.Count -gt 0) {
        Write-Host ''
        Write-Host 'Default-role differences:'
        foreach ($difference in $defaultDifferences) {
            $roleLabel = if ($difference.Role -eq 'DefaultCommunication') { 'communications default' } else { 'default' }
            Write-Host "  [$($difference.Type)] $roleLabel"
            Write-Host '    Saved selection:'
            Write-DeviceCollection -Devices @($difference.Saved)
            Write-Host '    Current selection:'
            Write-DeviceCollection -Devices @($difference.Current)

            if ($difference.RecallCanResolve) {
                $usesNewFallback = @($difference.Resolutions | Where-Object { $_.MatchKind -eq 'UniqueStableName' }).Count -gt 0
                $reason = if ($usesNewFallback) { 'YES (new stable-name fallback).' } else { 'YES (existing ID/name matching).' }
                Write-Host "    Recall impact: $reason" -ForegroundColor Green
            }
            else {
                Write-Host '    Recall impact: NO - at least one saved selection cannot be resolved unambiguously.' -ForegroundColor Red
            }
        }
    }
}

$localNames = @('.', 'localhost', '127.0.0.1', $env:COMPUTERNAME)
$localTargets = @($targets | Where-Object { $localNames -icontains $_ })
$remoteTargets = @($targets | Where-Object { $localNames -inotcontains $_ })
$resultsByTarget = @{}

foreach ($target in $localTargets) {
    $resultsByTarget[$target] = & $inspection $SavedDevicePath
}

$remoteErrors = @()
if ($remoteTargets.Count -gt 0) {
    $remoteResults = @(
        Invoke-Command -ComputerName $remoteTargets `
            -ThrottleLimit $ThrottleLimit `
            -ScriptBlock $inspection `
            -ArgumentList $SavedDevicePath `
            -ErrorAction Continue `
            -ErrorVariable +remoteErrors
    )

    foreach ($result in $remoteResults) {
        $resultTarget = [string]$result.PSComputerName
        if ([string]::IsNullOrWhiteSpace($resultTarget)) {
            $resultTarget = [string]$result.ComputerName
        }
        if (-not [string]::IsNullOrWhiteSpace($resultTarget)) {
            $resultsByTarget[$resultTarget] = $result
        }
    }
}

foreach ($target in $targets) {
    $result = $resultsByTarget[$target]
    if ($null -eq $result) {
        $matchingError = $remoteErrors | Where-Object {
            ([string]$_.OriginInfo.PSComputerName -ieq $target) -or
            ([string]$_.TargetObject -ieq $target)
        } | Select-Object -First 1
        $message = if ($matchingError) {
            $matchingError.Exception.Message
        }
        else {
            'The target returned no result. Check DNS, connectivity, and PowerShell remoting.'
        }
        $result = [pscustomobject]@{
            Success         = $false
            SkippedLowPower = $false
            Error           = $message
        }
    }
    Write-InspectionResult -Target $target -Result $result
}

$checked = @($targets | Where-Object {
        $result = $resultsByTarget[$_]
        $null -ne $result -and [bool]$result.Success -and -not [bool]$result.SkippedLowPower
    }).Count
$skipped = @($targets | Where-Object {
        $result = $resultsByTarget[$_]
        $null -ne $result -and [bool]$result.SkippedLowPower
    }).Count
$different = @($targets | Where-Object {
        $result = $resultsByTarget[$_]
        $null -ne $result -and [bool]$result.Success -and -not [bool]$result.SkippedLowPower -and
        (@($result.IdentityDifferences).Count + @($result.StateDifferences).Count + @($result.DefaultDifferences).Count -gt 0)
    }).Count
$failed = $targets.Count - $checked - $skipped

Write-Host ''
Write-Host "Summary: $($targets.Count) target(s), $checked checked, $different with differences, $skipped skipped (low power), $failed failed."

if ($different -gt 0 -or $failed -gt 0) {
    exit 1
}
