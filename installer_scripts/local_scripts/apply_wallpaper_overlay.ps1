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
    the cache or the wallpaper; its last stdout line is each text block's box in pixels,
    as JSON, for the designer's drag and resize. -ResolveFieldsOnly prints the resolved field values as
    JSON on the last stdout line. -ValidateOnly checks the config and background file
    and exits. -Serve renders previews for the app's designer from request files in
    -ServeDirectory, keeping PowerShell loaded between edits. None of these modes change
    anything on the computer.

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
    [switch]$ValidateOnly,

    [Parameter(Mandatory = $false)]
    [switch]$Serve,

    [Parameter(Mandatory = $false)]
    [string]$ServeDirectory,

    [Parameter(Mandatory = $false)]
    [int]$ParentProcessId = 0
)

# Constrained Language Mode (AppLocker/WDAC) blocks the .NET calls below, and execution
# policy bypass cannot change that. Check first, using only core cmdlets.
if ($ExecutionContext.SessionState.LanguageMode -ne 'FullLanguage') {
    Write-Output "ERROR: Wallpaper Overlay requires PowerShell FullLanguage mode, but this session is in $($ExecutionContext.SessionState.LanguageMode) mode (AppLocker/WDAC). Allow $PSCommandPath in your application control policy."
    exit 1
}

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

$script:RendererVersion = '1.3.0'
$script:SchemaVersion = 1
$script:ReferenceHeight = 1080.0
# The taskbar is presumed to be at the bottom of the screen, at the Windows 11 default
# height of 48 pixels at 100% scaling. Bottom positions are measured from its top edge.
$script:TaskbarHeight = 48.0
# Text block backdrops (blur and box), as fractions of the screen height: the margin
# around the text, the corner radius, and how far the blur fades in and out.
$script:BackdropMargin = 0.012
$script:BackdropCorner = 0.008
$script:BackdropFeather = 0.012
$script:IsPreview = $Serve -or -not [string]::IsNullOrWhiteSpace($PreviewOutput)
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
    'bottomLeft', 'bottomCenter', 'bottomRight',
    'custom'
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
        # Readability backdrop: a soft blur of the picture behind the text, and/or a box.
        if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $block -Name 'blur' -Default 0) -Minimum 0 -Maximum 100)) {
            $problems.Add("$label.blur must be a number from 0 to 100.")
        }
        $boxColor = Get-OptionalProperty -Object $block -Name 'boxColor'
        if ($null -ne $boxColor -and -not ($boxColor -is [string] -and $boxColor -match '^#[0-9A-Fa-f]{6}$')) {
            $problems.Add("$label.boxColor must be #RRGGBB.")
        }
        if (-not (Test-NumberInRange -Value (Get-OptionalProperty -Object $block -Name 'boxOpacity' -Default 50) -Minimum 0 -Maximum 100)) {
            $problems.Add("$label.boxOpacity must be a number from 0 to 100.")
        }

        $lines =@(Get-OptionalProperty -Object $block -Name 'lines' -Default @())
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

function Get-UsedFieldName {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config
    )

    # Names of fields that appear as {Name} in any line, so nothing else on the PC is read.
    $used = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
    foreach ($block in @(Get-OptionalProperty -Object $Config -Name 'blocks' -Default @())) {
        foreach ($line in @(Get-OptionalProperty -Object $block -Name 'lines' -Default @())) {
            $text = [string](Get-OptionalProperty -Object $line -Name 'text' -Default '')
            foreach ($match in [System.Text.RegularExpressions.Regex]::Matches($text, '\{([A-Za-z][A-Za-z0-9_]{0,63})\}')) {
                [void]$used.Add($match.Groups[1].Value)
            }
        }
    }
    return , $used
}

function Resolve-OverlayField {
    param(
        [Parameter(Mandatory = $true)]
        [object]$Config,

        [Parameter(Mandatory = $false)]
        [hashtable]$Overrides = @{},

        # Only the designer's "Test read" sets this; renders read just the fields they show.
        [Parameter(Mandatory = $false)]
        [switch]$IncludeUnused
    )

    $used = Get-UsedFieldName -Config $Config
    $values = [ordered]@{}
    foreach ($field in @(Get-OptionalProperty -Object $Config -Name 'fields' -Default @())) {
        $name = [string]$field.name
        if (-not $IncludeUnused -and -not $used.Contains($name)) {
            continue
        }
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

function Initialize-RenderQuality {
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.Graphics]$Graphics
    )

    $Graphics.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $Graphics.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
    $Graphics.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
    $Graphics.CompositingQuality = [System.Drawing.Drawing2D.CompositingQuality]::HighQuality
}

# The background scaled to the screen, kept between renders in -Serve mode so the
# designer's preview does not decode and resize the photo on every edit.
$script:ScaledBackground = $null

function Get-ScaledBackground {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $true)]
        [int]$Width,

        [Parameter(Mandatory = $true)]
        [int]$Height
    )

    $file = Get-Item -LiteralPath $Path
    $key = '{0}|{1}|{2}|{3}|{4}' -f $file.FullName, $file.Length, $file.LastWriteTimeUtc.Ticks, $Width, $Height
    if ($null -ne $script:ScaledBackground -and $script:ScaledBackground.Key -eq $key) {
        return $script:ScaledBackground.Bitmap
    }
    if ($null -ne $script:ScaledBackground) {
        $script:ScaledBackground.Bitmap.Dispose()
        $script:ScaledBackground = $null
    }

    $loaded = Read-BackgroundImage -Path $Path
    $bitmap = New-Object System.Drawing.Bitmap($Width, $Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $attributes = New-Object System.Drawing.Imaging.ImageAttributes
    try {
        Initialize-RenderQuality -Graphics $graphics
        $graphics.Clear([System.Drawing.Color]::Black)
        # Cover-crop the image, like Windows "Fill".
        $image = $loaded.Image
        $scale = [Math]::Max($Width / [double]$image.Width, $Height / [double]$image.Height)
        $drawWidth = $image.Width * $scale
        $drawHeight = $image.Height * $scale
        $destination = New-Object System.Drawing.RectangleF((($Width - $drawWidth) / 2.0), (($Height - $drawHeight) / 2.0), $drawWidth, $drawHeight)
        $attributes.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
        $graphics.DrawImage($image, [System.Drawing.Rectangle]::Round($destination), 0, 0, $image.Width, $image.Height, [System.Drawing.GraphicsUnit]::Pixel, $attributes)
    }
    catch {
        $bitmap.Dispose()
        throw
    }
    finally {
        $attributes.Dispose()
        $graphics.Dispose()
        $loaded.Image.Dispose()
        $loaded.Stream.Dispose()
    }

    $script:ScaledBackground = @{ Key = $key; Bitmap = $bitmap }
    return $bitmap
}

function Import-BackdropHelper {
    if ('CtsWallpaperOverlay.Backdrop' -as [type]) { return }
    # Fixed code, compiled once per process. Nothing from the layout is compiled or run.
    Add-Type -ReferencedAssemblies 'System.Drawing' -TypeDefinition @'
using System;
using System.Drawing;
using System.Drawing.Imaging;
using System.Runtime.InteropServices;

namespace CtsWallpaperOverlay
{
    public static class Backdrop
    {
        // Blurs the picture behind a rounded box. Over `feather` pixels across the box's
        // edge, the blur fades in from none just outside the box to full strength inside it.
        public static void SoftBlur(Bitmap bitmap, RectangleF box, float cornerRadius, int radius, float feather)
        {
            if (radius < 1 || box.Width <= 0 || box.Height <= 0) { return; }
            int pad = (int)Math.Ceiling(feather) + radius * 3 + 2;
            Rectangle area = Rectangle.FromLTRB(
                (int)Math.Floor(box.Left) - pad, (int)Math.Floor(box.Top) - pad,
                (int)Math.Ceiling(box.Right) + pad, (int)Math.Ceiling(box.Bottom) + pad);
            area.Intersect(new Rectangle(0, 0, bitmap.Width, bitmap.Height));
            if (area.Width <= 0 || area.Height <= 0) { return; }

            BitmapData data = bitmap.LockBits(area, ImageLockMode.ReadWrite, PixelFormat.Format32bppArgb);
            try
            {
                int w = area.Width;
                int h = area.Height;
                // Copy row by row: the stride is the whole bitmap's, so the locked area
                // ends w pixels into its last row.
                int[] pixels = new int[w * h];
                for (int y = 0; y < h; y++)
                {
                    Marshal.Copy(IntPtr.Add(data.Scan0, y * data.Stride), pixels, y * w, w);
                }

                float[][] channels = new float[4][];
                for (int c = 0; c < 4; c++) { channels[c] = new float[w * h]; }
                for (int y = 0; y < h; y++)
                {
                    for (int x = 0; x < w; x++)
                    {
                        int p = pixels[y * w + x];
                        int i = y * w + x;
                        channels[0][i] = p & 0xFF;
                        channels[1][i] = (p >> 8) & 0xFF;
                        channels[2][i] = (p >> 16) & 0xFF;
                        channels[3][i] = (p >> 24) & 0xFF;
                    }
                }

                // Three box blurs in each direction approximate a Gaussian blur.
                float[] scratch = new float[Math.Max(w, h)];
                float[][] blurred = new float[4][];
                for (int c = 0; c < 4; c++)
                {
                    blurred[c] = (float[])channels[c].Clone();
                    for (int pass = 0; pass < 3; pass++)
                    {
                        BoxBlur(blurred[c], w, h, radius, true, scratch);
                        BoxBlur(blurred[c], w, h, radius, false, scratch);
                    }
                }

                float cx = box.Left + box.Width / 2f - area.Left;
                float cy = box.Top + box.Height / 2f - area.Top;
                float hx = box.Width / 2f;
                float hy = box.Height / 2f;
                float r = Math.Min(cornerRadius, Math.Min(hx, hy));
                float edge = Math.Max(feather, 1f);
                for (int y = 0; y < h; y++)
                {
                    for (int x = 0; x < w; x++)
                    {
                        // Signed distance to the rounded box: negative inside, positive outside.
                        float qx = Math.Abs(x + 0.5f - cx) - (hx - r);
                        float qy = Math.Abs(y + 0.5f - cy) - (hy - r);
                        float ox = Math.Max(qx, 0f);
                        float oy = Math.Max(qy, 0f);
                        float d = (float)Math.Sqrt(ox * ox + oy * oy) + Math.Min(Math.Max(qx, qy), 0f) - r;
                        float t = (0.35f * edge - d) / edge;
                        if (t <= 0f) { continue; }
                        if (t > 1f) { t = 1f; }
                        t = t * t * (3f - 2f * t);

                        int i = y * w + x;
                        int b = Blend(channels[0][i], blurred[0][i], t);
                        int g = Blend(channels[1][i], blurred[1][i], t);
                        int rd = Blend(channels[2][i], blurred[2][i], t);
                        int a = Blend(channels[3][i], blurred[3][i], t);
                        pixels[y * w + x] = (a << 24) | (rd << 16) | (g << 8) | b;
                    }
                }
                for (int y = 0; y < h; y++)
                {
                    Marshal.Copy(pixels, y * w, IntPtr.Add(data.Scan0, y * data.Stride), w);
                }
            }
            finally
            {
                bitmap.UnlockBits(data);
            }
        }

        static int Blend(float from, float to, float t)
        {
            int value = (int)Math.Round(from + (to - from) * t);
            return value < 0 ? 0 : (value > 255 ? 255 : value);
        }

        // A running-sum box blur along rows (horizontal) or columns, clamping at the edges.
        static void BoxBlur(float[] values, int w, int h, int radius, bool horizontal, float[] scratch)
        {
            int lines = horizontal ? h : w;
            int length = horizontal ? w : h;
            int step = horizontal ? 1 : w;
            float scale = 1f / (radius * 2 + 1);
            for (int line = 0; line < lines; line++)
            {
                int start = horizontal ? line * w : line;
                float sum = 0f;
                for (int k = -radius; k <= radius; k++)
                {
                    int j = Math.Min(Math.Max(k, 0), length - 1);
                    sum += values[start + j * step];
                }
                for (int j = 0; j < length; j++)
                {
                    scratch[j] = sum * scale;
                    int add = Math.Min(j + radius + 1, length - 1);
                    int remove = Math.Max(j - radius, 0);
                    sum += values[start + add * step] - values[start + remove * step];
                }
                for (int j = 0; j < length; j++) { values[start + j * step] = scratch[j]; }
            }
        }
    }
}
'@
}

function Get-RoundedRectanglePath {
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.RectangleF]$Rectangle,

        [Parameter(Mandatory = $true)]
        [double]$Radius
    )

    $path = New-Object System.Drawing.Drawing2D.GraphicsPath
    $r = [Math]::Min($Radius, [Math]::Min($Rectangle.Width, $Rectangle.Height) / 2.0)
    if ($r -le 0) {
        $path.AddRectangle($Rectangle)
        return , $path
    }
    $d = [single]($r * 2)
    $path.AddArc($Rectangle.Left, $Rectangle.Top, $d, $d, 180, 90)
    $path.AddArc($Rectangle.Right - $d, $Rectangle.Top, $d, $d, 270, 90)
    $path.AddArc($Rectangle.Right - $d, $Rectangle.Bottom - $d, $d, $d, 0, 90)
    $path.AddArc($Rectangle.Left, $Rectangle.Bottom - $d, $d, $d, 90, 90)
    $path.CloseFigure()
    return , $path
}

# Draws a block's readability backdrop: a soft blur of the picture behind the text,
# then an optional box of solid color. Both cover the text plus a margin around it.
function Invoke-BlockBackdrop {
    param(
        [Parameter(Mandatory = $true)]
        [System.Drawing.Bitmap]$Bitmap,

        [Parameter(Mandatory = $true)]
        [System.Drawing.Graphics]$Graphics,

        [Parameter(Mandatory = $true)]
        [object]$Block,

        [Parameter(Mandatory = $true)]
        [double]$Left,

        [Parameter(Mandatory = $true)]
        [double]$Top,

        [Parameter(Mandatory = $true)]
        [double]$BlockWidth,

        [Parameter(Mandatory = $true)]
        [double]$BlockHeight,

        [Parameter(Mandatory = $true)]
        [int]$ScreenHeight
    )

    $blur = [double](Get-OptionalProperty -Object $Block -Name 'blur' -Default 0)
    $boxColor = Get-OptionalProperty -Object $Block -Name 'boxColor'
    if ($blur -le 0 -and $null -eq $boxColor) { return }
    if ($BlockWidth -le 0 -or $BlockHeight -le 0) { return }

    $margin = $script:BackdropMargin * $ScreenHeight
    $corner = $script:BackdropCorner * $ScreenHeight
    $box = New-Object System.Drawing.RectangleF(
        [single]($Left - $margin), [single]($Top - $margin),
        [single]($BlockWidth + 2 * $margin), [single]($BlockHeight + 2 * $margin))

    if ($blur -gt 0) {
        Import-BackdropHelper
        # Blur strength 100 is a blur radius of 2.5% of the screen height, per pass.
        $radius = [int][Math]::Max(1, [Math]::Round($blur / 100.0 * 0.025 * $ScreenHeight))
        $feather = $script:BackdropFeather * $ScreenHeight + $radius / 2.0
        $Graphics.Flush()
        [CtsWallpaperOverlay.Backdrop]::SoftBlur($Bitmap, $box, [single]$corner, $radius, [single]$feather)
    }

    if ($null -ne $boxColor) {
        $opacity = [double](Get-OptionalProperty -Object $Block -Name 'boxOpacity' -Default 50)
        $rgb = ConvertTo-DrawingColor $boxColor
        $alpha = [int][Math]::Round([Math]::Min(100, [Math]::Max(0, $opacity)) * 2.55)
        $path = Get-RoundedRectanglePath -Rectangle $box -Radius $corner
        $brush = New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb($alpha, $rgb))
        try {
            $Graphics.FillPath($brush, $path)
        }
        finally {
            $brush.Dispose()
            $path.Dispose()
        }
    }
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
        [string]$OutputPath,

        # Height of the taskbar in pixels. Previews presume 100% scaling at 1080 pixels tall.
        [Parameter(Mandatory = $false)]
        [double]$TaskbarPixels = -1
    )

    if ($TaskbarPixels -lt 0) {
        $TaskbarPixels = $script:TaskbarHeight * $Height / $script:ReferenceHeight
    }

    # Background: solid color, or a copy of the image scaled like Windows "Fill".
    $color = Get-OptionalProperty -Object $Config.background -Name 'color'
    if ($null -ne $color) {
        $bitmap = New-Object System.Drawing.Bitmap($Width, $Height, [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    }
    else {
        $scaled = Get-ScaledBackground -Path $BackgroundPath -Width $Width -Height $Height
        $bitmap = $scaled.Clone((New-Object System.Drawing.Rectangle(0, 0, $Width, $Height)), [System.Drawing.Imaging.PixelFormat]::Format32bppArgb)
    }
    $graphics = [System.Drawing.Graphics]::FromImage($bitmap)
    $disposables = New-Object System.Collections.Generic.List[System.IDisposable]
    $fontCache = @{}

    try {
        Initialize-RenderQuality -Graphics $graphics
        if ($null -ne $color) {
            $graphics.Clear((ConvertTo-DrawingColor $color))
        }

        $pixelScale = $Height / $script:ReferenceHeight
        $format = [System.Drawing.StringFormat]::GenericTypographic
        # Where each block landed, in pixels. Preview mode reports this so the designer
        # can draw selection boxes for drag and resize.
        $layout = New-Object System.Collections.Generic.List[object]
        $placed = New-Object System.Collections.Generic.List[object]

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
            # The bottom edge is the top of the taskbar, so bottom text isn't hidden behind it.
            $anchor = [string]$block.anchor
            $offsetX = [double](Get-OptionalProperty -Object $block -Name 'offsetX' -Default 0) / 100.0 * $Width
            $offsetY = [double](Get-OptionalProperty -Object $block -Name 'offsetY' -Default 0) / 100.0 * $Height

            if ($anchor -eq 'custom') {
                # A block placed by dragging: the offsets are the point where its top meets
                # its left edge, center or right edge (by line alignment), measured from the
                # screen's top-left corner. Longer text grows away from that point.
                $alignFactor = switch ($align) { 'right' { 1.0 } 'center' { 0.5 } default { 0.0 } }
                $left = $offsetX - $alignFactor * $blockWidth
                $top = $offsetY
            }
            else {
                if ($anchor -match 'Left$') { $left = $offsetX }
                elseif ($anchor -match 'Right$') { $left = $Width - $offsetX - $blockWidth }
                else { $left = ($Width - $blockWidth) / 2.0 + $offsetX }

                if ($anchor -match '^top') { $top = $offsetY }
                elseif ($anchor -match '^bottom') { $top = $Height - $TaskbarPixels - $offsetY - $blockHeight }
                else { $top = ($Height - $blockHeight) / 2.0 + $offsetY }
            }

            $layout.Add([ordered]@{
                    left   = [Math]::Round($left, 2)
                    top    = [Math]::Round($top, 2)
                    width  = [Math]::Round($blockWidth, 2)
                    height = [Math]::Round($blockHeight, 2)
                })

            $placed.Add([pscustomobject]@{
                    Block    = $block
                    Measured = $measured
                    Align    = $align
                    Left     = $left
                    Top      = $top
                    Width    = $blockWidth
                    Height   = $blockHeight
                })
        }

        # Backdrops go under all text, so one block's blur never softens another block's text.
        foreach ($item in $placed) {
            Invoke-BlockBackdrop -Bitmap $bitmap -Graphics $graphics -Block $item.Block -Left $item.Left -Top $item.Top -BlockWidth $item.Width -BlockHeight $item.Height -ScreenHeight $Height
        }

        foreach ($item in $placed) {
            $y = $item.Top
            foreach ($entry in $item.Measured) {
                if ($null -ne $entry.Path) {
                    switch ($item.Align) {
                        'right' { $x = $item.Left + $item.Width - $entry.Width }
                        'center' { $x = $item.Left + ($item.Width - $entry.Width) / 2.0 }
                        default { $x = $item.Left }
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
        # Previews may ask for BMP, which is much faster to write than PNG.
        $imageFormat = if ($OutputPath -match '(?i)\.bmp$') {
            [System.Drawing.Imaging.ImageFormat]::Bmp
        }
        else {
            [System.Drawing.Imaging.ImageFormat]::Png
        }
        $bitmap.Save($temporary, $imageFormat)
        Move-Item -LiteralPath $temporary -Destination $OutputPath -Force
        return , $layout.ToArray()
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

[System.Runtime.InteropServices.DllImport("user32.dll")]
public static extern uint GetDpiForSystem();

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

    # The taskbar grows with display scaling (for example 72 pixels at 150%).
    $dpi = 96
    try {
        $systemDpi = [CtsWallpaperOverlay.NativeMethods]::GetDpiForSystem()
        if ($systemDpi -gt 0) { $dpi = [int]$systemDpi }
    }
    catch {
        Write-OverlayLog -Level WARNING -Message "Could not read display scaling; presuming 100%: $($_.Exception.Message)"
    }
    $taskbar = [Math]::Round($script:TaskbarHeight * $dpi / 96.0)
    return @{ Width = $width; Height = $height; TaskbarPixels = $taskbar }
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
# Loading and previews
###############################################################################

function Read-OverlayProfile {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $false)]
        [AllowEmptyString()]
        [AllowNull()]
        [string]$AssetDirectory
    )

    $Path = [System.IO.Path]::GetFullPath($Path)
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) {
        throw "Config file not found: $Path"
    }
    if ((Get-Item -LiteralPath $Path).Length -gt 1MB) {
        throw "Config file is larger than 1 MB: $Path"
    }

    $text = [System.IO.File]::ReadAllText($Path)
    $parsed = $text | ConvertFrom-Json
    Assert-OverlayConfig -Config $parsed

    # Preview renders an unsaved config from a temp folder; the image stays in the profile folder.
    $directory = if ([string]::IsNullOrWhiteSpace($AssetDirectory)) {
        Split-Path -Parent $Path
    }
    else {
        [System.IO.Path]::GetFullPath($AssetDirectory)
    }
    $background = $null
    $image = Get-OptionalProperty -Object $parsed.background -Name 'image'
    if ($null -ne $image) {
        $background = Join-Path $directory $image
        if (-not (Test-Path -LiteralPath $background -PathType Leaf)) {
            throw "Background image not found: $background"
        }
    }

    return @{ Path = $Path; Text = $text; Config = $parsed; BackgroundPath = $background }
}

function Invoke-OverlayPreview {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Path,

        [Parameter(Mandatory = $false)]
        [AllowEmptyString()]
        [AllowNull()]
        [string]$AssetDirectory,

        [Parameter(Mandatory = $true)]
        [string]$OutputPath,

        [Parameter(Mandatory = $true)]
        [int]$Width,

        [Parameter(Mandatory = $true)]
        [int]$Height,

        [Parameter(Mandatory = $false)]
        [hashtable]$Overrides = @{}
    )

    $overlayProfile = Read-OverlayProfile -Path $Path -AssetDirectory $AssetDirectory
    $Width = [Math]::Min([Math]::Max($Width, 320), 7680)
    $Height = [Math]::Min([Math]::Max($Height, 240), 4320)
    $values = Resolve-OverlayField -Config $overlayProfile.Config -Overrides $Overrides
    $OutputPath = [System.IO.Path]::GetFullPath($OutputPath)
    $layout = Invoke-OverlayRender -Config $overlayProfile.Config -Values $values -BackgroundPath $overlayProfile.BackgroundPath -Width $Width -Height $Height -OutputPath $OutputPath
    Write-OverlayLog -Level INFO -Message "Preview written to $OutputPath ($Width x $Height)"
    # The last stdout line is the block layout as JSON, for the designer.
    $layoutResult = [ordered]@{ width = $Width; height = $Height; blocks = @($layout) }
    [Console]::Out.WriteLine(($layoutResult | ConvertTo-Json -Compress -Depth 4))
}

function Invoke-OverlayPreviewRequest {
    param(
        [Parameter(Mandatory = $true)]
        [string]$RequestText,

        [Parameter(Mandatory = $true)]
        [string]$Directory
    )

    $request = $RequestText | ConvertFrom-Json
    $output = [System.IO.Path]::GetFullPath([string]$request.output)
    # Previews may only be written into the server's own folder.
    if (-not ([System.IO.Path]::GetDirectoryName($output)).Equals($Directory, [System.StringComparison]::OrdinalIgnoreCase) -or
        $output -notmatch '(?i)\.(bmp|png)$') {
        throw "Preview output must be a .bmp or .png file in $Directory."
    }
    $requestOverrides = @{}
    $samples = Get-OptionalProperty -Object $request -Name 'samples'
    if ($null -ne $samples) {
        foreach ($property in $samples.PSObject.Properties) {
            $requestOverrides[$property.Name] = [string]$property.Value
        }
    }
    $asset = [string](Get-OptionalProperty -Object $request -Name 'assetDirectory' -Default '')
    Invoke-OverlayPreview -Path ([string]$request.configPath) -AssetDirectory $asset -OutputPath $output -Width ([int]$request.width) -Height ([int]$request.height) -Overrides $requestOverrides
}

function Invoke-OverlayPreviewServer {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Directory,

        [Parameter(Mandatory = $false)]
        [int]$ParentId = 0
    )

    # Serves the app's designer, so PowerShell, System.Drawing, system values and the scaled
    # background are loaded once instead of for every edit. The app writes request.json into
    # its own temp folder; each answer goes to response_<id>.txt, ending with
    # "@@END <id> <0|1>". (Files, because Windows PowerShell does not read stdin when it is
    # started by the app.) Like -PreviewOutput, this never changes the registry, the cache or
    # the wallpaper. It stops when the folder is deleted, the app exits, or after 30 idle minutes.
    $Directory = [System.IO.Path]::GetFullPath($Directory).TrimEnd('\')
    if (-not (Test-Path -LiteralPath $Directory -PathType Container)) {
        throw "Preview folder not found: $Directory"
    }
    $requestPath = Join-Path $Directory 'request.json'
    $lastRequest = [DateTime]::UtcNow
    $lastParentCheck = [DateTime]::MinValue
    $utf8 = New-Object System.Text.UTF8Encoding($false)

    while ($true) {
        $now = [DateTime]::UtcNow
        if (($now - $lastParentCheck).TotalSeconds -ge 1) {
            $lastParentCheck = $now
            if (-not [System.IO.Directory]::Exists($Directory)) { break }
            if ($ParentId -gt 0) {
                try { [System.Diagnostics.Process]::GetProcessById($ParentId).Dispose() }
                catch { break }
            }
            if (($now - $lastRequest).TotalMinutes -ge 30) { break }
        }

        if (-not [System.IO.File]::Exists($requestPath)) {
            # Answer quickly while someone is editing; poll gently when idle.
            $delay = if (($now - $lastRequest).TotalSeconds -lt 10) { 15 } else { 150 }
            Start-Sleep -Milliseconds $delay
            continue
        }

        try {
            $requestText = [System.IO.File]::ReadAllText($requestPath)
            [System.IO.File]::Delete($requestPath)
        }
        catch {
            # The app may still be replacing it; try again shortly.
            Start-Sleep -Milliseconds 15
            continue
        }
        $lastRequest = [DateTime]::UtcNow

        $id = 0
        if ($requestText -match '"id"\s*:\s*(\d{1,9})') { $id = [int]$Matches[1] }
        $status = 0
        $script:Warnings.Clear()
        $captured = New-Object System.IO.StringWriter
        $console = [Console]::Out
        [Console]::SetOut($captured)
        try {
            Invoke-OverlayPreviewRequest -RequestText $requestText -Directory $Directory
        }
        catch {
            Write-OverlayLog -Level ERROR -Message "Preview failed: $($_.Exception.Message)"
            $status = 1
        }
        finally {
            [Console]::SetOut($console)
        }
        $captured.WriteLine("@@END $id $status")

        $responsePath = Join-Path $Directory ("response_$id.txt")
        $temporary = "$responsePath.tmp"
        [System.IO.File]::WriteAllText($temporary, $captured.ToString(), $utf8)
        Move-Item -LiteralPath $temporary -Destination $responsePath -Force
    }
}

###############################################################################
# Main
###############################################################################

try {
    Add-Type -AssemblyName System.Drawing

    if ($Serve) {
        if ([string]::IsNullOrWhiteSpace($ServeDirectory)) {
            throw '-Serve needs -ServeDirectory.'
        }
        Invoke-OverlayPreviewServer -Directory $ServeDirectory -ParentId $ParentProcessId
        exit 0
    }

    $overlayProfile = Read-OverlayProfile -Path $ConfigPath -AssetDirectory $AssetDirectory
    $ConfigPath = $overlayProfile.Path
    $configText = $overlayProfile.Text
    $config = $overlayProfile.Config
    $backgroundPath = $overlayProfile.BackgroundPath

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
        $values = Resolve-OverlayField -Config $config -Overrides $overrides -IncludeUnused
        $result = [ordered]@{ fields = $values; warnings = @($script:Warnings) }
        [Console]::Out.WriteLine(($result | ConvertTo-Json -Compress -Depth 4))
        exit 0
    }

    if ($script:IsPreview) {
        Invoke-OverlayPreview -Path $ConfigPath -AssetDirectory $AssetDirectory -OutputPath $PreviewOutput -Width $PreviewWidth -Height $PreviewHeight -Overrides $overrides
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
        taskbar  = $screen.TaskbarPixels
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

    Invoke-OverlayRender -Config $config -Values $values -BackgroundPath $backgroundPath -Width $screen.Width -Height $screen.Height -TaskbarPixels $screen.TaskbarPixels -OutputPath $outputPath | Out-Null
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
