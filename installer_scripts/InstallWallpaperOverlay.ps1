Param(
    [Parameter(Mandatory = $true)]
    [string]$PC,
    [Parameter(Mandatory = $false)]
    $standalone = "true",
    [Parameter(Mandatory = $true)]
    [string]$profileFolder
)

###############################################################################
# Installs Wallpaper Overlay, the built-in replacement for Sysinternals BGInfo.
#
# Parameter profileFolder: the full path to a wallpaper overlay profile folder.
# Relative names are resolved beneath the repository's \WallpaperOverlay directory.
# The folder must contain:
#    - wallpaper_overlay.json (create it with the app's Wallpaper designer)
#    - the background image named in the config, if the config uses an image
#
# On the target this script:
#    - copies the renderer to C:\ProgramData\CTS\apply_wallpaper_overlay.ps1
#    - replaces C:\ProgramData\CTS\WallpaperOverlay\ with the profile's config and image
#    - writes the Startup launcher cts_wallpaper_startup.bat (Cleanup.ps1 merges it)
#    - removes a previous BGInfo deployment (its Startup bat, Bginfo64.exe, the .bgi
#      and the background image the .bgi refers to), because both set the wallpaper
###############################################################################

# Workaround for passing in booleans from Python
if ($standalone -eq "true") {
    $standalone = $true
}
else {
    $standalone = $false
}

Import-Module (Join-Path $PSScriptRoot 'shared\SharedHelpers.psm1') -Force

$isLocal = Test-IsLocalComputer -ComputerName $PC

Write-Output "INFO: Installing Wallpaper Overlay"

function Remove-LegacyBgInfo {
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory = $true)]
        [string]$CtsFolder,

        [Parameter(Mandatory = $true)]
        [string]$StartupFolder
    )

    $bgInfoStartupBat = Join-Path $StartupFolder 'cts_bginfo_startup.bat'
    if (Test-Path -LiteralPath $bgInfoStartupBat) {
        if ($PSCmdlet.ShouldProcess($bgInfoStartupBat, 'Remove BGInfo Startup bat')) {
            Remove-Item -LiteralPath $bgInfoStartupBat -Force -ErrorAction Stop
            Write-Output "INFO: Removed BGInfo Startup bat (replaced by Wallpaper Overlay): $bgInfoStartupBat"
        }
    }

    $bgiFiles = @(Get-ChildItem -LiteralPath $CtsFolder -File -Filter '*.bgi' -ErrorAction SilentlyContinue)
    foreach ($bgi in $bgiFiles) {
        # The .bgi is binary, but it stores the wallpaper path as plain text. That path may
        # point anywhere (older profiles used C:\Temp), but InstallBGInfo.ps1 always copied the
        # image into C:\ProgramData\CTS under the same file name. Only that file is removed.
        $content = [System.Text.Encoding]::GetEncoding(28591).GetString([System.IO.File]::ReadAllBytes($bgi.FullName))
        $imageMatches = [System.Text.RegularExpressions.Regex]::Matches(
            $content,
            '(?i)[A-Z]:\\(?:[^\x00-\x1F\\/:*?"<>|]+\\)*([^\x00-\x1F\\/:*?"<>|]+\.(?:jpg|jpeg|png|bmp|gif))')

        if ($imageMatches.Count -eq 0) {
            Write-Output "WARNING: Could not find the background image path in $($bgi.Name); leaving any BGInfo background image in place."
        }

        $imageNames = @($imageMatches | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
        foreach ($imageName in $imageNames) {
            $imagePath = Join-Path $CtsFolder $imageName
            if ((Test-Path -LiteralPath $imagePath -PathType Leaf) -and $PSCmdlet.ShouldProcess($imagePath, 'Remove BGInfo background image')) {
                Remove-Item -LiteralPath $imagePath -Force -ErrorAction Stop
                Write-Output "INFO: Removed BGInfo background image: $imagePath"
            }
        }

        if ($PSCmdlet.ShouldProcess($bgi.FullName, 'Remove BGInfo config')) {
            Remove-Item -LiteralPath $bgi.FullName -Force -ErrorAction Stop
            Write-Output "INFO: Removed BGInfo config: $($bgi.FullName)"
        }
    }

    $bgInfoExe = Join-Path $CtsFolder 'Bginfo64.exe'
    if ((Test-Path -LiteralPath $bgInfoExe) -and $PSCmdlet.ShouldProcess($bgInfoExe, 'Remove BGInfo executable')) {
        Remove-Item -LiteralPath $bgInfoExe -Force -ErrorAction Stop
        Write-Output "INFO: Removed BGInfo executable: $bgInfoExe"
    }
}

try {

    if ($standalone -and -not $isLocal) {
        if (-not (Test-HostReachable -ComputerName $PC -TimeoutMilliseconds 1000)) {
            throw "$PC is not reachable"
        }
    }

    # Create C:\ProgramData\CTS folder if it doesn't exist (the orchestrator does not create it)
    Invoke-LocalOrRemote -ComputerName $PC -IsLocal $isLocal -ScriptBlock {
        if (!(Test-Path -Path 'C:\ProgramData\CTS')) {
            New-Item -ItemType Directory -Path 'C:\ProgramData\CTS' -Force | Out-Null
        }
    } | Out-Null

    if ($isLocal) { $prefix = "C:\" }
    else { $prefix = "\\$PC\C$\" }

    # --- Source paths ---
    if ([System.IO.Path]::IsPathRooted($profileFolder)) {
        $sourceProfileDir = [System.IO.Path]::GetFullPath($profileFolder)
    }
    else {
        $sourceProfileDir = Join-Path (Join-Path $PSScriptRoot '..\WallpaperOverlay') $profileFolder
    }

    if (-not (Test-Path -LiteralPath $sourceProfileDir -PathType Container)) {
        throw "$PC Wallpaper overlay profile folder not found: $sourceProfileDir"
    }

    $sourceConfig = Join-Path $sourceProfileDir 'wallpaper_overlay.json'
    if (-not (Test-Path -LiteralPath $sourceConfig -PathType Leaf)) {
        throw "$PC wallpaper_overlay.json not found in $sourceProfileDir. Create it with the Wallpaper designer."
    }

    $rendererSource = Join-Path $PSScriptRoot 'local_scripts\apply_wallpaper_overlay.ps1'
    $launcherSource = Join-Path $PSScriptRoot 'local_scripts\run_apply_wallpaper_overlay.bat'
    foreach ($required in @($rendererSource, $launcherSource)) {
        if (-not (Test-Path -LiteralPath $required -PathType Leaf)) {
            throw "$PC Missing required repo file: $required"
        }
    }

    # Validate with the renderer itself, so the rules match what the target will run.
    & $rendererSource -ConfigPath $sourceConfig -ValidateOnly
    if ($LASTEXITCODE -ne 0) {
        throw "$PC Wallpaper overlay config is not valid: $sourceConfig"
    }

    $config = Get-Content -LiteralPath $sourceConfig -Raw | ConvertFrom-Json
    $imageName = $null
    if ($null -ne $config.background.PSObject.Properties['image']) {
        $imageName = [string]$config.background.image
    }

    # --- Destination paths on target ---
    $ctsFolder = Join-Path $prefix 'ProgramData\CTS'
    $overlayFolder = Join-Path $ctsFolder 'WallpaperOverlay'
    $startupFolder = Join-Path $prefix 'ProgramData\Microsoft\Windows\Start Menu\Programs\StartUp'
    $rendererDestination = Join-Path $ctsFolder 'apply_wallpaper_overlay.ps1'
    $startupBatPath = Join-Path $startupFolder 'cts_wallpaper_startup.bat'

    if (-not (Test-Path -LiteralPath $ctsFolder)) {
        throw "$PC CTS folder not found: $ctsFolder"
    }
    if (-not (Test-Path -LiteralPath $startupFolder)) {
        throw "$PC Startup folder not found: $startupFolder"
    }

    # Replace the deployed profile so stale images don't linger.
    if (Test-Path -LiteralPath $overlayFolder) {
        Get-ChildItem -LiteralPath $overlayFolder -File | Remove-Item -Force -ErrorAction Stop
    }
    else {
        New-Item -ItemType Directory -Path $overlayFolder -Force | Out-Null
    }

    Copy-ItemWithRetry -LiteralPath $sourceConfig -Destination (Join-Path $overlayFolder 'wallpaper_overlay.json')
    if ($null -ne $imageName) {
        Copy-ItemWithRetry -LiteralPath (Join-Path $sourceProfileDir $imageName) -Destination (Join-Path $overlayFolder $imageName)
    }
    Copy-ItemWithRetry -LiteralPath $rendererSource -Destination $rendererDestination

    # This script owns its own Startup bat. Consolidation/ordering is handled by Cleanup.ps1.
    Set-ContentWithRetry -LiteralPath $startupBatPath -Value @(Get-Content -LiteralPath $launcherSource)

    # Wallpaper Overlay and BGInfo both set the wallpaper; only one may run.
    Remove-LegacyBgInfo -CtsFolder $ctsFolder -StartupFolder $startupFolder

    # Verify files
    $requiredFiles = @(
        $rendererDestination,
        (Join-Path $overlayFolder 'wallpaper_overlay.json'),
        $startupBatPath
    )
    if ($null -ne $imageName) {
        $requiredFiles += (Join-Path $overlayFolder $imageName)
    }
    foreach ($file in $requiredFiles) {
        if (-not (Test-Path -LiteralPath $file)) {
            throw "$PC $file not found after copy"
        }
    }

    Write-Output "INFO: Wallpaper Overlay installation complete"
}
catch {
    Write-Output "ERROR: InstallWallpaperOverlay failed: $_"
    Exit 1
}

Start-Sleep 1
Exit 0
