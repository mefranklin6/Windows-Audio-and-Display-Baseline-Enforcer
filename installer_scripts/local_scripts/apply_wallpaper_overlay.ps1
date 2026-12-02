<#
.SYNOPSIS
    Renders text over a background image and applies it as the current user's wallpaper.

.DESCRIPTION
    Wallpaper Overlay renderer. It replaces Sysinternals BGInfo for this project.

    The script runs at login from the Startup folder in the user's own session. It reads a
    JSON layout (wallpaper_overlay.json), resolves the configured fields (built-in values,
    environment variables and read-only registry values), draws the text with an optional
    outline, and applies the result as the user's wallpaper in Fill mode.

    Output is cached per user in %LOCALAPPDATA%\CTS\WallpaperOverlay. When the fingerprint
    of the config, background, resolved values, screen size and renderer version has not
    changed, and the wallpaper still points to the cached render, the script exits without
    rendering again.

    The config is data only. It is never executed, no expressions are evaluated, and only
    HKLM/HKCU registry values are read.

    Preview mode (-PreviewOutput) renders to a PNG file and never changes the registry,
    the cache or the wallpaper. -ResolveFieldsOnly prints the resolved field values as
    JSON on the last stdout line. -ValidateOnly checks the config and background file
    and exits. None of these three modes change anything on the computer.

    Requires Windows PowerShell 5.1 or PowerShell 7 in FullLanguage mode.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [string]$ConfigPath = 'C:\ProgramData\CTS\WallpaperOverlay\wallpaper_overlay.json',

    [Parameter(Mandatory = $false)]
    [switch]$Force,

    [Parameter(Mandatory = $false)]
    [string]$PreviewOutput,

    [Parameter(Mandatory = $false)]
    [int]$PreviewWidth = 1920,

    [Parameter(Mandatory = $false)]
    [int]$PreviewHeight = 1080,

    [Parameter(Mandatory = $false)]
    [string]$SampleValuesPath,

    [Parameter(Mandatory = $false)]
    [string]$AssetDirectory,

    [Parameter(Mandatory = $false)]
    [switch]$ResolveFieldsOnly,

    [Parameter(Mandatory = $false)]
    [switch]$ValidateOnly
)

# Constrained Language Mode (AppLocker/WDAC) blocks the .NET calls below, and execution
# policy bypass cannot change that. Check first, using only core cmdlets.
if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
    Write-Output "ERROR: Wallpaper Overlay requires PowerShell FullLanguage mode, but this session is in $($ExecutionContext.SessionState.LanguageMode) mode (AppLocker/WDAC). Allow $PSCommandPath in your application control policy."
    exit 1
}

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$script:RendererVersion = '1.0.0'
$script:SchemaVersion = 1
$script:ReferenceHeight = 1080.0
$script:IsPreview = -not [string]::IsNullOrWhiteSpace($PreviewOutput)
$script:LogPath = $null
$script:Warnings = New-Object System.Collections.Generic.List[string]

$script:BuiltinNames = @(
    'UserName', 'UserDomain', 'UserUpn',
    'ComputerName', 'MachineDomain',
    'IPv4Address', 'OSCaption', 'OSBuild',
    'BiosSerialNumber', 'Manufacturer', 'Model',
    'BootTime', 'RenderDate'
)
$script:Anchors = @(
    'topLeft', 'topCenter', 'topRight',
    'middleLeft', 'center', 'middleRight',
    'bottomLeft', 'bottomCenter', 'bottomRight'
)
$script:ImageExtensions = @('.jpg', '.jpeg', '.png', '.bmp', '.gif')

###############################################################################
# Logging
###############################################################################

function Write-OverlayLog {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('INFO', 'WARNING', 'ERROR')]
        [string]$Level,

        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    $line = '{0}: {1}' -f $Level, $Message
    [Console]::Out.WriteLine($line)

    if ($Level -eq 'WARNING') {
        $script:Warnings.Add($Message)
    }

    if ($null -ne $script:LogPath) {
        try {
            $stamp = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss')
            [System.IO.File]::AppendAllText($script:LogPath, "$stamp $line`r`n", [System.Text.Encoding]::UTF8)
        }
        catch {
            # The log is best effort; stdout already has the message.
            [Console]::Out.WriteLine("WARNING: Could not write to log file $($script:LogPath): $($_.Exception.Message)")
        }
    }
}

function Initialize-OverlayLog {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Directory
    )

    $path = Join-Path $Directory 'apply.log'
    try {
        if ((Test-Path -LiteralPath $path) -and ((Get-Item -LiteralPath $path).Length -gt 256KB)) {
            Move-Item -LiteralPath $path -Destination (Join-Path $Directory 'apply.old.log') -Force
        }
        $script:LogPath = $path
    }
    catch {
        $script:LogPath = $null
        Write-OverlayLog -Level WARNING -Message "Logging to file is disabled: $($_.Exception.Message)"
    }
}

###############################################################################
# Config validation
###############################################################################

function Get-OptionalProperty {
    param(
        [Parameter(Mandatory = $true)]
        [AllowNull()]
        [object]$Object,

        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $false)]
        [AllowNull()]
        [object]$Default = $null
    )

    if ($null -eq $Object) { return $Default }
    $property = $Object.PSObject.Properties[$Name]
    if ($null -eq $property -or $null -eq $property.Value) { return $Default }
    return $property.Value
}

function Test-ColorString {
    param([AllowNull()][object]$Value)
    return ($Value -is [string]) -and ($Value -match '^#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$')
}

function ConvertTo-DrawingColor {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Hex
    )

    $digits = $Hex.Substring(1)
    if ($digits.Length -eq 6) { $digits = 'FF' + $digits }
    $argb = [System.Convert]::ToUInt32($digits, 16)
    return [System.Drawing.Color]::FromArgb(
        [int](($argb -shr 24) -band 0xFF),
        [int](($argb -shr 16) -band 0xFF),
        [int](($argb -shr 8) -band 0xFF),
        [int]($argb -band 0xFF))
}

function Test-NumberInRange {
    param(
        [AllowNull()][object]$Value,
        [double]$Minimum,
        [double]$Maximum
    )

    if ($null -eq $Value) { return $false }
    if (-not ($Value -is [int] -or $Value -is [long] -or $Value -is [double] -or $Value -is [decimal])) { return $false }
    $number = [double]$Value
    return ($number -ge $Minimum) -and ($number -le $Maximum)
}

function Test-BackgroundImageName {
    param([AllowNull()][object]$Name)

    if (-not ($Name -is [string]) -or [string]::IsNullOrWhiteSpace($Name)) { return $false }
    if ($Name.Length -gt 255) { return $false }
    if ($Name -match '[\\/:*?"<>|]' -or $Name -match '\.\.') { return $false }
    $extension = [System.IO.Path]::GetExtension($Name).ToLowerInvariant()
    return $script:ImageExtensions -contains $extension
}

function Assert-OverlayConfig {
    <#
        Throws with a list of every problem found. The rules match
        deployment_orchestrator_app/lib/wallpaper_overlay.dart.
    #>
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    $problems = New-Object System.Collections.Generic.List[string]

    $schema = Get-OptionalProperty -Object $Config -Name 'schemaVersion'
    if ($schema -ne $script:SchemaVersion) {
        $problems.Add("schemaVersion must be $($script:SchemaVersion).")
    }

    $background = Get-OptionalProperty -Object $Config -Name 'background'
    if ($null -eq $background) {
        $problems.Add('background is required.')
    }
    else {
        $image = Get-OptionalProperty -Object $background -Name 'image'
        $color = Get-OptionalProperty -Object $background -Name 'color'
        if (($null -eq $image) -eq ($null -eq $color)) {
            $problems.Add('background must have exactly one of "image" or "color".')
        }
        elseif ($null -ne $image -and -not (Test-BackgroundImageName $image)) {
            $problems.Add('background.image must be a file name (no folders) ending in .jpg, .jpeg, .png, .bmp or .gif.')
        }
        elseif ($null -ne $color -and -not (Test-ColorString $color)) {
            $problems.Add('background.color must be #RRGGBB or #AARRGGBB.')
        }
    }

    $fields = @(Get-OptionalProperty -Object $Config -Name 'fields' -Default @())
    if ($fields.Count -gt 64) { $problems.Add('At most 64 fields are allowed.') }
    $seenNames = @{}
    for ($i = 0; $i -lt $fields.Count; $i++) {
        $field = $fields[$i]
        $name = Get-OptionalProperty -Object $field -Name 'name'
        $label = "fields[$i]"
        if (-not ($name -is [string]) -or $name -notmatch '^[A-Za-z][A-Za-z0-9_]{0,63}$') {
            $problems.Add("$label.name must start with a letter and contain only letters, digits and underscores (max 64).")
        }
        else {
            $label = "Field '$name'"
            if ($seenNames.ContainsKey($name.ToLowerInvariant())) {
                $problems.Add("$label is defined more than once.")
            }
            $seenNames[$name.ToLowerInvariant()] = $true
        }

        $fallback = Get-OptionalProperty -Object $field -Name 'fallback'
        if ($null -ne $fallback -and (-not ($fallback -is [string]) -or $fallback.Length -gt 256)) {
            $problems.Add("$label fallback must be text of at most 256 characters.")
        }

        switch (Get-OptionalProperty -Object $field -Name 'source') {
            'builtin' {
                if ($script:BuiltinNames -notcontains (Get-OptionalProperty -Object $field -Name 'builtin')) {
                    $problems.Add("$label builtin must be one of: $($script:BuiltinNames -join ', ').")
                }
            }
            'env' {
                $variable = Get-OptionalProperty -Object $field -Name 'variable'
                if (-not ($variable -is [string]) -or $variable -notmatch '^[A-Za-z0-9_().-]{1,128}$') {
                    $problems.Add("$label variable must be an environment variable name.")
                }
            }
            'registry' {
                $hive = Get-OptionalProperty -Object $field -Name 'hive'
                if (@('HKLM', 'HKCU') -notcontains $hive) {
                    $problems.Add("$label hive must be HKLM or HKCU.")
                }
                $path = Get-OptionalProperty -Object $field -Name 'path'
                if (-not ($path -is [string]) -or [string]::IsNullOrWhiteSpace($path) -or $path.Length -gt 512 -or $path -match '[\x00-\x1F]') {
                    $problems.Add("$label path must be a registry key path such as SOFTWARE\Contoso.")
                }
                $valueName = Get-OptionalProperty -Object $field -Name 'value' -Default ''
                if (-not ($valueName -is [string]) -or $valueName.Length -gt 256) {
                    $problems.Add("$label value must be a registry value name of at most 256 characters (empty for the default value).")
                }
                $view = Get-OptionalProperty -Object $field -Name 'view' -Default 64
                if (@(32, 64) -notcontains $view) {
                    $problems.Add("$label view must be 32 or 64.")
                }
            }
            default {
                $problems.Add("$label source must be builtin, env or registry.")
            }
        }
    }

    $blocks = @(Get-OptionalProperty -Object $Config -Name 'blocks' -Default @())
    if ($blocks.Count -gt 32) { $problems.Add('At most 32 text blocks are allowed.') }
    for ($b = 0; $b -lt $blocks.Count; $b++) {
        $block = $blocks[$b]
        $label = "blocks[$b]"
        if ($script:Anchors -notcontains (Get-OptionalProperty -Object $block -Name 'anchor')) {
            $problems.Add("$label.anchor must be one of: $($script:Anchors -join ', ').")
        }
        foreach ($axis in @('offsetX', 'offsetY')) {
            if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $block -Name $axis -Default 0) -Minimum -100 -Maximum 100)) {
                $problems.Add("$label.$axis must be a number from -100 to 100 (percent of the screen).")
            }
        }
        if (@('left', 'center', 'right') -notcontains (Get-OptionalProperty -Object $block -Name 'align' -Default 'left')) {
            $problems.Add("$label.align must be left, center or right.")
        }
        if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $block -Name 'lineSpacing' -Default 1.0) -Minimum 0.5 -Maximum 3)) {
            $problems.Add("$label.lineSpacing must be a number from 0.5 to 3.")
        }

        $lines = @(Get-OptionalProperty -Object $block -Name 'lines' -Default @())
        if ($lines.Count -eq 0 -or $lines.Count -gt 64) {
            $problems.Add("$label must have from 1 to 64 lines.")
        }
        for ($l = 0; $l -lt $lines.Count; $l++) {
            $line = $lines[$l]
            $lineLabel = "$label.lines[$l]"
            $text = Get-OptionalProperty -Object $line -Name 'text' -Default ''
            if (-not ($text -is [string]) -or $text.Length -gt 512) {
                $problems.Add("$lineLabel.text must be text of at most 512 characters.")
            }
            $font = Get-OptionalProperty -Object $line -Name 'font' -Default 'Segoe UI'
            if (-not ($font -is [string]) -or $font.Length -lt 1 -or $font.Length -gt 64) {
                $problems.Add("$lineLabel.font must be a font family name.")
            }
            if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $line -Name 'size' -Default 3) -Minimum 0.5 -Maximum 50)) {
                $problems.Add("$lineLabel.size must be a number from 0.5 to 50 (percent of the screen height).")
            }
            foreach ($flag in @('bold', 'italic')) {
                $flagValue = Get-OptionalProperty -Object $line -Name $flag -Default $false
                if (-not ($flagValue -is [bool])) {
                    $problems.Add("$lineLabel.$flag must be true or false.")
                }
            }
            if (-not (Test-ColorString (Get-OptionalProperty -Object $line -Name 'fill' -Default '#FFFFFF'))) {
                $problems.Add("$lineLabel.fill must be #RRGGBB or #AARRGGBB.")
            }
            $outline = Get-OptionalProperty -Object $line -Name 'outline'
            if ($null -ne $outline -and -not (Test-ColorString $outline)) {
                $problems.Add("$lineLabel.outline must be #RRGGBB or #AARRGGBB.")
            }
            if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $line -Name 'outlineWidth' -Default 0) -Minimum 0 -Maximum 20)) {
                $problems.Add("$lineLabel.outlineWidth must be a number from 0 to 20 (pixels at 1080p).")
            }
        }
    }

    if ($problems.Count -gt 0) {
        throw ("Invalid wallpaper overlay config:`n - " + ($problems -join "`n - "))
    }
}

###############################################################################
# Field resolution
###############################################################################

$script:CimCache = @{}

function Get-CachedCimInstance {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Win32_BIOS', 'Win32_ComputerSystem', 'Win32_OperatingSystem')]
        [string]$ClassName
    )

    if (-not $script:CimCache.ContainsKey($ClassName)) {
        try {
            $script:CimCache[$ClassName] = Get-CimInstance -ClassName $ClassName -ErrorAction Stop | Select-Object -First 1
        }
        catch {
            Write-OverlayLog -Level WARNING -Message "Could not query $($ClassName): $($_.Exception.Message)"
            $script:CimCache[$ClassName] = $null
        }
    }
    return $script:CimCache[$ClassName]
}

function Get-PrimaryIPv4Address {
    $candidates = foreach ($adapter in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
        if ($adapter.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
        if ($adapter.NetworkInterfaceType -eq [System.Net.NetworkInformation.NetworkInterfaceType]::Loopback -or
            $adapter.NetworkInterfaceType -eq [System.Net.NetworkInformation.NetworkInterfaceType]::Tunnel) { continue }

        $properties = $adapter.GetIPProperties()
        $hasGateway = @($properties.GatewayAddresses | Where-Object {
                $_.Address.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork -and
                $_.Address.ToString() -ne '0.0.0.0'
            }).Count -gt 0

        foreach ($unicast in $properties.UnicastAddresses) {
            $address = $unicast.Address
            if ($address.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) { continue }
            $text = $address.ToString()
            if ($text.StartsWith('169.254.') -or $text.StartsWith('127.')) { continue }
            [pscustomobject]@{ Address = $text; HasGateway = $hasGateway }
        }
    }

    $best = @($candidates | Sort-Object -Property @{ Expression = 'HasGateway'; Descending = $true }) | Select-Object -First 1
    if ($null -eq $best) { return '' }
    return $best.Address
}

function Get-UserPrincipalName {
    $whoami = Join-Path $env:SystemRoot 'System32\whoami.exe'
    if (-not (Test-Path -LiteralPath $whoami)) { return '' }

    $previous = $ErrorActionPreference
    $ErrorActionPreference = 'Continue'
    try {
        $output = & $whoami /upn 2>&1 | Where-Object { $_ -is [string] }
        if ($LASTEXITCODE -ne 0) { return '' }
        return (@($output) -join '').Trim()
    }
    catch {
        return ''
    }
    finally {
        $ErrorActionPreference = $previous
    }
}

function Get-OSBuildText {
    try {
        $key = Get-ItemProperty -LiteralPath 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
        $build = Get-OptionalProperty -Object $key -Name 'CurrentBuild' -Default ''
        $ubr = Get-OptionalProperty -Object $key -Name 'UBR'
        $display = Get-OptionalProperty -Object $key -Name 'DisplayVersion' -Default ''
        $number = if ($null -ne $ubr) { "$build.$ubr" } else { "$build" }
        if ([string]::IsNullOrWhiteSpace($display)) { return $number }
        return "$display ($number)"
    }
    catch {
        return [System.Environment]::OSVersion.Version.ToString()
    }
}

function Get-BuiltinValue {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name
    )

    switch ($Name) {
        'UserName' { return [System.Environment]::UserName }
        'UserDomain' { return [System.Environment]::UserDomainName }
        'UserUpn' { return Get-UserPrincipalName }
        'ComputerName' { return [System.Environment]::MachineName }
        'MachineDomain' {
            $cs = Get-CachedCimInstance Win32_ComputerSystem
            if ($null -eq $cs) { return '' }
            return [string]$cs.Domain
        }
        'IPv4Address' { return Get-PrimaryIPv4Address }
        'OSCaption' {
            $os = Get-CachedCimInstance Win32_OperatingSystem
            if ($null -eq $os) { return '' }
            return [string]$os.Caption
        }
        'OSBuild' { return Get-OSBuildText }
        'BiosSerialNumber' {
            $bios = Get-CachedCimInstance Win32_BIOS
            if ($null -eq $bios) { return '' }
            return [string]$bios.SerialNumber
        }
        'Manufacturer' {
            $cs = Get-CachedCimInstance Win32_ComputerSystem
            if ($null -eq $cs) { return '' }
            return [string]$cs.Manufacturer
        }
        'Model' {
            $cs = Get-CachedCimInstance Win32_ComputerSystem
            if ($null -eq $cs) { return '' }
            return [string]$cs.Model
        }
        'BootTime' {
            $os = Get-CachedCimInstance Win32_OperatingSystem
            if ($null -eq $os -or $null -eq $os.LastBootUpTime) { return '' }
            return ([datetime]$os.LastBootUpTime).ToString('g')
        }
        'RenderDate' { return (Get-Date).ToString('d') }
    }
    return ''
}

function Get-RegistryFieldValue {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Field
    )

    $hive = if ((Get-OptionalProperty -Object $Field -Name 'hive') -eq 'HKCU') {
        [Microsoft.Win32.RegistryHive]::CurrentUser
    }
    else {
        [Microsoft.Win32.RegistryHive]::LocalMachine
    }
    $view = if ((Get-OptionalProperty -Object $Field -Name 'view' -Default 64) -eq 32) {
        [Microsoft.Win32.RegistryView]::Registry32
    }
    else {
        [Microsoft.Win32.RegistryView]::Registry64
    }
    $path = ([string](Get-OptionalProperty -Object $Field -Name 'path')).Trim().Trim('\')
    $valueName = [string](Get-OptionalProperty -Object $Field -Name 'value' -Default '')

    $baseKey = $null
    $subKey = $null
    try {
        $baseKey = [Microsoft.Win32.RegistryKey]::OpenBaseKey($hive, $view)
        # Read-only: the second argument (writable) is false.
        $subKey = $baseKey.OpenSubKey($path, $false)
        if ($null -eq $subKey) { return $null }
        $value = $subKey.GetValue($valueName, $null)
        if ($null -eq $value) { return $null }
        if ($value -is [byte[]]) { return [System.BitConverter]::ToString($value) }
        if ($value -is [string[]]) { return ($value -join ', ') }
        return [string]$value
    }
    catch {
        Write-OverlayLog -Level WARNING -Message "Could not read registry value for field '$($Field.name)': $($_.Exception.Message)"
        return $null
    }
    finally {
        if ($null -ne $subKey) { $subKey.Dispose() }
        if ($null -ne $baseKey) { $baseKey.Dispose() }
    }
}

function ConvertTo-SafeText {
    param(
        [AllowNull()]
        [object]$Value
    )

    if ($null -eq $Value) { return '' }
    $text = ([string]$Value) -replace '[\x00-\x1F\x7F]', ' '
    $text = $text.Trim()
    if ($text.Length -gt 256) { $text = $text.Substring(0, 256) }
    return $text
}

function Resolve-OverlayField {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config,

        [Parameter(Mandatory = $false)]
        [hashtable]$Overrides = @{}
    )

    $values = [ordered]@{}
    foreach ($field in @(Get-OptionalProperty -Object $Config -Name 'fields' -Default @())) {
        $name = [string]$field.name
        if ($Overrides.ContainsKey($name)) {
            $values[$name] = ConvertTo-SafeText $Overrides[$name]
            continue
        }

        $raw = $null
        switch ($field.source) {
            'builtin' { $raw = Get-BuiltinValue -Name ([string]$field.builtin) }
            'env' { $raw = [System.Environment]::GetEnvironmentVariable([string]$field.variable) }
            'registry' { $raw = Get-RegistryFieldValue -Field $field }
        }

        $text = ConvertTo-SafeText $raw
        if ([string]::IsNullOrEmpty($text)) {
            $text = ConvertTo-SafeText (Get-OptionalProperty -Object $field -Name 'fallback' -Default '')
        }
        $values[$name] = $text
    }
    return $values
}

function Expand-OverlayText {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Template,

        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Values
    )

    # The evaluator runs in this function's scope, so it can read $fieldValues.
    $fieldValues = $Values
    $evaluator = [System.Text.RegularExpressions.MatchEvaluator] {
        param($match)
        $name = $match.Groups[1].Value
        foreach ($key in $fieldValues.Keys) {
            if ($key -ieq $name) { return [string]$fieldValues[$key] }
        }
        Write-OverlayLog -Level WARNING -Message "Unknown field {$name} in text '$Template'. Add a field with that name or fix the spelling."
        return $match.Value
    }
    # Plain substitution only; nothing in the template is evaluated.
    return [System.Text.RegularExpressions.Regex]::Replace($Template, '\{([A-Za-z][A-Za-z0-9_]{0,63})\}', $evaluator)
}

###############################################################################
# Rendering
###############################################################################

function Get-FontFamilyOrFallback {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $true)]
        [hashtable]$Cache
    )

    if ($Cache.ContainsKey($Name)) { return $Cache[$Name] }
    try {
        $family = New-Object System.Drawing.FontFamily($Name)
    }
    catch {
        Write-OverlayLog -Level WARNING -Message "Font '$Name' is not installed; using Segoe UI instead."
        $family = New-Object System.Drawing.FontFamily('Segoe UI')
    }
    $Cache[$Name] = $family
    return $family
}

function Get-FontStyle {
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.FontFamily]$Family,

        [bool]$Bold,
        [bool]$Italic
    )

    $style = [System.Drawing.FontStyle]::Regular
    if ($Bold) { $style = $style -bor [System.Drawing.FontStyle]::Bold }
    if ($Italic) { $style = $style -bor [System.Drawing.FontStyle]::Italic }
    if ($Family.IsStyleAvailable($style)) { return $style }
    foreach ($candidate in @([System.Drawing.FontStyle]::Regular, [System.Drawing.FontStyle]::Bold)) {
        if ($Family.IsStyleAvailable($candidate)) { return $candidate }
    }
    return $style
}

function Read-BackgroundImage {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    # Load through a memory copy so the file is not locked while rendering.
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    $stream = New-Object System.IO.MemoryStream(, $bytes)
    $image = [System.Drawing.Image]::FromStream($stream, $true, $true)
    return @{ Image = $image; Stream = $stream }
}

function Invoke-OverlayRender {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config,

        [Parameter(Mandatory = $true)]
        [System.Collections.IDictionary]$Values,

        [Parameter(Mandatory = $false)]
        [AllowNull()]
        [string]$BackgroundPath,

        [Parameter(Mandatory = $true)]
        [int]$Width,

        [Parameter(Mandatory = $true)]
        [int]$Height,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath
    )

    $bitmap = New-Object System.Drawing.Bitmap($Width, $Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $disposables = New-Object System.Collections.Generic.List[System.IDisposable]
    $fontCache = @{}

    try {
        $graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
        $graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
        $graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality

        # Background: solid color, or the image cover-cropped like Windows "Fill".
        $background = $Config.background
        $color = Get-OptionalProperty -Object $background -Name 'color'
        if ($null -ne $color) {
            $graphics.Clear((ConvertTo-DrawingColor $color))
        }
        else {
            $graphics.Clear([System.Drawing.Color]::Black)
            $loaded = Read-BackgroundImage -Path $BackgroundPath
            $disposables.Add($loaded.Image)
            $disposables.Add($loaded.Stream)
            $image = $loaded.Image
            $scale = [Math]::Max($Width / [double]$image.Width, $Height / [double]$image.Height)
            $drawWidth = $image.Width * $scale
            $drawHeight = $image.Height * $scale
            $destination = New-Object System.Drawing.RectangleF((($Width - $drawWidth) / 2.0), (($Height - $drawHeight) / 2.0), $drawWidth, $drawHeight)
            $attributes = New-Object System.Drawing.Imaging.ImageAttributes
            $disposables.Add($attributes)
            $attributes.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
            $graphics.DrawImage($image, [System.Drawing.Rectangle]::Round($destination), 0, 0, $image.Width, $image.Height, [System.Drawing.GraphicsUnit]::Pixel, $attributes)
        }

        $pixelScale = $Height / $script:ReferenceHeight
        $format = [System.Drawing.StringFormat]::GenericTypographic

        foreach ($block in @(Get-OptionalProperty -Object $Config -Name 'blocks' -Default @())) {
            $align = Get-OptionalProperty -Object $block -Name 'align' -Default 'left'
            $lineSpacing = [double](Get-OptionalProperty -Object $block -Name 'lineSpacing' -Default 1.0)

            # Measure every line first so the block can be positioned as a whole.
            $measured = New-Object System.Collections.Generic.List[object]
            $blockWidth = 0.0
            $blockHeight = 0.0
            foreach ($line in @($block.lines)) {
                $text = Expand-OverlayText -Template ([string](Get-OptionalProperty -Object $line -Name 'text' -Default '')) -Values $Values
                $family = Get-FontFamilyOrFallback -Name ([string](Get-OptionalProperty -Object $line -Name 'font' -Default 'Segoe UI')) -Cache $fontCache
                $style = Get-FontStyle -Family $family -Bold ([bool](Get-OptionalProperty -Object $line -Name 'bold' -Default $false)) -Italic ([bool](Get-OptionalProperty -Object $line -Name 'italic' -Default $false))
                $emSize = [double](Get-OptionalProperty -Object $line -Name 'size' -Default 3) / 100.0 * $Height
                $outlineWidth = [double](Get-OptionalProperty -Object $line -Name 'outlineWidth' -Default 0) * $pixelScale
                $outline = Get-OptionalProperty -Object $line -Name 'outline'
                if ($null -eq $outline) { $outlineWidth = 0 }

                $lineHeight = $family.GetLineSpacing($style) / [double]$family.GetEmHeight($style) * $emSize * $lineSpacing

                $path = $null
                $inkRight = 0.0
                if ($text.Length -gt 0) {
                    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
                    $disposables.Add($path)
                    $path.AddString($text, $family, [int]$style, [single]$emSize, (New-Object System.Drawing.PointF(0, 0)), $format)
                    $bounds = $path.GetBounds()
                    $inkRight = $bounds.Right + $outlineWidth
                }

                $measured.Add([pscustomobject]@{
                        Path         = $path
                        Width        = $inkRight
                        Height       = $lineHeight
                        Fill         = [string](Get-OptionalProperty -Object $line -Name 'fill' -Default '#FFFFFF')
                        Outline      = $outline
                        OutlineWidth = $outlineWidth
                    })
                $blockWidth = [Math]::Max($blockWidth, $inkRight)
                $blockHeight += $lineHeight
            }

            # Anchor the block, then apply the offsets (percent of the screen, inward from the anchored edge).
            $anchor = [string]$block.anchor
            $offsetX = [double](Get-OptionalProperty -Object $block -Name 'offsetX' -Default 0) / 100.0 * $Width
            $offsetY = [double](Get-OptionalProperty -Object $block -Name 'offsetY' -Default 0) / 100.0 * $Height

            if ($anchor -match 'Left$') { $left = $offsetX }
            elseif ($anchor -match 'Right$') { $left = $Width - $offsetX - $blockWidth }
            else { $left = ($Width - $blockWidth) / 2.0 + $offsetX }

            if ($anchor -match '^top') { $top = $offsetY }
            elseif ($anchor -match '^bottom') { $top = $Height - $offsetY - $blockHeight }
            else { $top = ($Height - $blockHeight) / 2.0 + $offsetY }

            $y = $top
            foreach ($entry in $measured) {
                if ($null -ne $entry.Path) {
                    switch ($align) {
                        'right' { $x = $left + $blockWidth - $entry.Width }
                        'center' { $x = $left + ($blockWidth - $entry.Width) / 2.0 }
                        default { $x = $left }
                    }

                    $matrix = New-Object System.Drawing.Drawing2D.Matrix
                    $disposables.Add($matrix)
                    $matrix.Translate([single]$x, [single]$y)
                    $entry.Path.Transform($matrix)

                    if ($entry.OutlineWidth -gt 0) {
                        # The pen is centered on the glyph edge, and the fill covers the inner half,
                        # so double the width to get the requested visible outline.
                        $pen = New-Object System.Drawing.Pen((ConvertTo-DrawingColor $entry.Outline), [single]($entry.OutlineWidth * 2))
                        $disposables.Add($pen)
                        $pen.LineJoin = [System.Drawing.Drawing2D.LineJoin]::Round
                        $graphics.DrawPath($pen, $entry.Path)
                    }

                    $brush = New-Object System.Drawing.SolidBrush((ConvertTo-DrawingColor $entry.Fill))
                    $disposables.Add($brush)
                    $graphics.FillPath($brush, $entry.Path)
                }
                $y += $entry.Height
            }
        }

        $temporary = "$OutputPath.$PID.tmp"
        $bitmap.Save($temporary, [System.Drawing.Imaging.ImageFormat]::Png)
        Move-Item -LiteralPath $temporary -Destination $OutputPath -Force
    }
    finally {
        foreach ($item in $disposables) { $item.Dispose() }
        foreach ($family in $fontCache.Values) { $family.Dispose() }
        $graphics.Dispose()
        $bitmap.Dispose()
    }
}

###############################################################################
# Applying
###############################################################################

function Import-NativeMethod {
    if ('CtsWallpaperOverlay.NativeMethods' -as [type]) { return }
    Add-Type -Namespace 'CtsWallpaperOverlay' -Name 'NativeMethods' -MemberDefinition @'
[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern bool SetProcessDPIAware();

[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern int GetSystemMetrics(int index);

[System.Runtime.InteropServices.DllImport("user32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode, SetLastError = true)]
public static extern bool SystemParametersInfo(uint action, uint uiParam, string pvParam, uint winIni);
'@
}

function Get-PrimaryScreenSize {
    Import-NativeMethod
    # Without DPI awareness Windows reports scaled sizes; we need physical pixels.
    [void][CtsWallpaperOverlay.NativeMethods]::SetProcessDPIAware()
    $width = [CtsWallpaperOverlay.NativeMethods]::GetSystemMetrics(0)
    $height = [CtsWallpaperOverlay.NativeMethods]::GetSystemMetrics(1)
    if ($width -le 0 -or $height -le 0) {
        throw 'Could not read the primary screen size.'
    }
    return @{ Width = $width; Height = $height }
}

function Test-WallpaperPolicy {
    foreach ($root in @('HKCU:', 'HKLM:')) {
        $path = "$root\Software\Microsoft\Windows\CurrentVersion\Policies\System"
        try {
            $policy = Get-ItemProperty -LiteralPath $path -ErrorAction Stop
            if (-not [string]::IsNullOrWhiteSpace((Get-OptionalProperty -Object $policy -Name 'Wallpaper' -Default ''))) {
                Write-OverlayLog -Level WARNING -Message "A wallpaper policy is set in $path. Group Policy will override the overlay wallpaper."
            }
        }
        catch [System.Management.Automation.ItemNotFoundException] {
            continue
        }
    }
}

function Invoke-WallpaperApply {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    Import-NativeMethod
    $desktopKey = 'HKCU:\Control Panel\Desktop'
    # 10 = Fill: the render already matches the primary screen, and other monitors are filled.
    Set-ItemProperty -LiteralPath $desktopKey -Name 'WallpaperStyle' -Value '10'
    Set-ItemProperty -LiteralPath $desktopKey -Name 'TileWallpaper' -Value '0'

    $SPI_SETDESKWALLPAPER = 0x0014
    $SPIF_UPDATEINIFILE = 0x01
    $SPIF_SENDCHANGE = 0x02
    $ok = [CtsWallpaperOverlay.NativeMethods]::SystemParametersInfo($SPI_SETDESKWALLPAPER, 0, $Path, ($SPIF_UPDATEINIFILE -bor $SPIF_SENDCHANGE))
    if (-not $ok) {
        $code = [System.Runtime.InteropServices.Marshal]::GetLastWin32Error()
        throw "SystemParametersInfo failed to set the wallpaper (Win32 error $code)."
    }
}

function Get-TextSha256 {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyString()]
        [string]$Text
    )

    # The CryptoServiceProvider implementation is FIPS compliant; SHA256Managed is not.
    $sha = New-Object System.Security.Cryptography.SHA256CryptoServiceProvider
    try {
        $hash = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($Text))
        return ([System.BitConverter]::ToString($hash) -replace '-', '').ToLowerInvariant()
    }
    finally {
        $sha.Dispose()
    }
}

function Get-FileSha256 {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path
    )

    $sha = New-Object System.Security.Cryptography.SHA256CryptoServiceProvider
    $stream = [System.IO.File]::OpenRead($Path)
    try {
        $hash = $sha.ComputeHash($stream)
        return ([System.BitConverter]::ToString($hash) -replace '-', '').ToLowerInvariant()
    }
    finally {
        $stream.Dispose()
        $sha.Dispose()
    }
}

###############################################################################
# Main
###############################################################################

try {
    Add-Type -AssemblyName System.Drawing

    $ConfigPath = [System.IO.Path]::GetFullPath($ConfigPath)
    if (-not (Test-Path -LiteralPath $ConfigPath -PathType Leaf)) {
        throw "Config file not found: $ConfigPath"
    }
    if ((Get-Item -LiteralPath $ConfigPath).Length -gt 1MB) {
        throw "Config file is larger than 1 MB: $ConfigPath"
    }

    $configText = [System.IO.File]::ReadAllText($ConfigPath)
    $config = $configText | ConvertFrom-Json
    Assert-OverlayConfig -Config $config

    # Preview renders an unsaved config from a temp folder; the image stays in the profile folder.
    $configDirectory = if ([string]::IsNullOrWhiteSpace($AssetDirectory)) {
        Split-Path -Parent $ConfigPath
    }
    else {
        [System.IO.Path]::GetFullPath($AssetDirectory)
    }
    $backgroundPath = $null
    $imageName = Get-OptionalProperty -Object $config.background -Name 'image'
    if ($null -ne $imageName) {
        $backgroundPath = Join-Path $configDirectory $imageName
        if (-not (Test-Path -LiteralPath $backgroundPath -PathType Leaf)) {
            throw "Background image not found: $backgroundPath"
        }
    }

    if ($ValidateOnly) {
        Write-OverlayLog -Level INFO -Message "Wallpaper overlay config is valid: $ConfigPath"
        exit 0
    }

    $overrides = @{}
    if (-not [string]::IsNullOrWhiteSpace($SampleValuesPath)) {
        $sample = [System.IO.File]::ReadAllText($SampleValuesPath) | ConvertFrom-Json
        foreach ($property in $sample.PSObject.Properties) {
            $overrides[$property.Name] = [string]$property.Value
        }
    }

    if ($ResolveFieldsOnly) {
        $values = Resolve-OverlayField -Config $config -Overrides $overrides
        $result = [ordered]@{ fields = $values; warnings = @($script:Warnings) }
        [Console]::Out.WriteLine(($result | ConvertTo-Json -Compress -Depth 4))
        exit 0
    }

    if ($script:IsPreview) {
        $width = [Math]::Min([Math]::Max($PreviewWidth, 320), 7680)
        $height = [Math]::Min([Math]::Max($PreviewHeight, 240), 4320)
        $values = Resolve-OverlayField -Config $config -Overrides $overrides
        $outputPath = [System.IO.Path]::GetFullPath($PreviewOutput)
        Invoke-OverlayRender -Config $config -Values $values -BackgroundPath $backgroundPath -Width $width -Height $height -OutputPath $outputPath
        Write-OverlayLog -Level INFO -Message "Preview written to $outputPath ($width x $height)"
        exit 0
    }

    # Per-user cache and log.
    $localAppData = [System.Environment]::GetFolderPath([System.Environment+SpecialFolder]::LocalApplicationData)
    if ([string]::IsNullOrWhiteSpace($localAppData)) {
        throw 'The user profile has no LocalApplicationData folder.'
    }
    $cacheDirectory = Join-Path $localAppData 'CTS\WallpaperOverlay'
    if (-not (Test-Path -LiteralPath $cacheDirectory)) {
        New-Item -ItemType Directory -Path $cacheDirectory -Force | Out-Null
    }
    Initialize-OverlayLog -Directory $cacheDirectory

    Test-WallpaperPolicy

    $screen = Get-PrimaryScreenSize
    $values = Resolve-OverlayField -Config $config

    $imageHash = if ($null -ne $backgroundPath) { Get-FileSha256 -Path $backgroundPath } else { '' }
    $fingerprintSource = [ordered]@{
        renderer = $script:RendererVersion
        config   = Get-TextSha256 -Text $configText
        image    = $imageHash
        width    = $screen.Width
        height   = $screen.Height
        values   = $values
    } | ConvertTo-Json -Compress -Depth 4
    $fingerprint = Get-TextSha256 -Text $fingerprintSource

    $statePath = Join-Path $cacheDirectory 'state.json'
    $outputPath = Join-Path $cacheDirectory ('wallpaper_{0}.png' -f $fingerprint.Substring(0, 12))

    if (-not $Force -and (Test-Path -LiteralPath $statePath) -and (Test-Path -LiteralPath $outputPath)) {
        try {
            $state = [System.IO.File]::ReadAllText($statePath) | ConvertFrom-Json
            $current = (Get-ItemProperty -LiteralPath 'HKCU:\Control Panel\Desktop' -ErrorAction Stop).Wallpaper
            if ($state.fingerprint -eq $fingerprint -and ([string]$current) -ieq $outputPath) {
                Write-OverlayLog -Level INFO -Message 'Wallpaper is up to date; nothing to render.'
                exit 0
            }
        }
        catch {
            Write-OverlayLog -Level WARNING -Message "Ignoring unreadable cache state: $($_.Exception.Message)"
        }
    }

    Invoke-OverlayRender -Config $config -Values $values -BackgroundPath $backgroundPath -Width $screen.Width -Height $screen.Height -OutputPath $outputPath
    Invoke-WallpaperApply -Path $outputPath

    $state = [ordered]@{
        fingerprint = $fingerprint
        output      = $outputPath
        renderer    = $script:RendererVersion
        renderedAt  = (Get-Date).ToString('o')
    } | ConvertTo-Json
    [System.IO.File]::WriteAllText($statePath, $state, [System.Text.Encoding]::UTF8)

    # Windows keeps its own copy of the applied wallpaper, so older renders can go.
    Get-ChildItem -LiteralPath $cacheDirectory -File -Filter 'wallpaper_*.png' |
    Where-Object { $_.FullName -ne $outputPath } |
    ForEach-Object {
        $oldRender = $_.FullName
        try {
            Remove-Item -LiteralPath $oldRender -Force -ErrorAction Stop
        }
        catch {
            Write-OverlayLog -Level WARNING -Message "Could not remove old render $($oldRender): $($_.Exception.Message)"
        }
    }

    Write-OverlayLog -Level INFO -Message "Applied wallpaper $outputPath ($($screen.Width) x $($screen.Height))"
    exit 0
}
catch {
    Write-OverlayLog -Level ERROR -Message "Wallpaper Overlay failed: $($_.Exception.Message)"
    exit 1
}
