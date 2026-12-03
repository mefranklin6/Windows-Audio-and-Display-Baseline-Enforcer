Param(
    # Required outside GitHub Actions: this test changes C:\ProgramData on the machine it runs on.
    [Parameter(Mandatory = $false)]
    [switch]$DisposableMachine
)

###############################################################################
# Integration test for login setup: runs the real InstallWallpaperOverlay.ps1 and
# Cleanup.ps1 against localhost and checks the av_config_recall.bat they produce.
#
# Run it only on a throwaway Windows machine, such as a CI runner. It creates and
# deletes files in C:\ProgramData\CTS and the all-users Startup folder, so it would
# break a real deployment. It needs an elevated PowerShell.
#
# Display and audio installers download modules, so this test stands in for them by
# placing the Startup bats they write. Everything after that is the real code.
#
# Usage: powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\powershell\Test-StartupBatch.ps1
###############################################################################

$ErrorActionPreference = 'Stop'

if ($env:GITHUB_ACTIONS -ne 'true' -and -not $DisposableMachine) {
    Write-Output 'ERROR: This test changes C:\ProgramData. Run it only on a disposable machine, with -DisposableMachine.'
    exit 1
}
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    Write-Output 'ERROR: This test needs an elevated PowerShell.'
    exit 1
}

$repoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$installers = Join-Path $repoRoot 'installer_scripts'
$localScripts = Join-Path $installers 'local_scripts'
$profileFolder = Join-Path $repoRoot 'examples\wallpaper_overlay'
$ctsFolder = 'C:\ProgramData\CTS'
$startupFolder = 'C:\ProgramData\Microsoft\Windows\Start Menu\Programs\StartUp'
$recallBat = Join-Path $startupFolder 'av_config_recall.bat'
$dedicatedBats = @('cts_display_startup.bat', 'cts_audio_startup.bat', 'cts_bginfo_startup.bat', 'cts_wallpaper_startup.bat')

$displayPattern = '(?i)recall_display_config\.ps1'
$audioPattern = '(?i)recall_audio_config\.ps1'
$wallpaperPattern = '(?i)apply_wallpaper_overlay\.ps1'
$bgInfoPattern = '(?i)bginfo'
$bgInfoLine = 'start "" "C:\ProgramData\CTS\Bginfo64.exe" "C:\ProgramData\CTS\layout.bgi" /timer:0 /nolicprompt /silent'

$script:Failures = New-Object System.Collections.Generic.List[string]

function Assert-Condition {
    param(
        [Parameter(Mandatory = $true)]
        [bool]$Condition,

        [Parameter(Mandatory = $true)]
        [string]$Message
    )

    if ($Condition) {
        Write-Output "  ok: $Message"
    }
    else {
        Write-Output "  FAILED: $Message"
        $script:Failures.Add("$($script:Scenario): $Message")
    }
}

function Initialize-TestTarget {
    foreach ($name in @($dedicatedBats) + 'av_config_recall.bat') {
        $path = Join-Path $startupFolder $name
        if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force }
    }
    if (Test-Path -LiteralPath $ctsFolder) { Remove-Item -LiteralPath $ctsFolder -Recurse -Force }
    # The orchestrator creates this before it runs installers with standalone "false".
    New-Item -ItemType Directory -Path $ctsFolder -Force | Out-Null
    New-Item -ItemType Directory -Path $startupFolder -Force | Out-Null
}

function Invoke-RepoScript {
    param(
        [Parameter(Mandatory = $true)]
        [string]$Name,

        [Parameter(Mandatory = $false)]
        [string[]]$Arguments = @()
    )

    # Same calling convention as the app: <script> <PC> false [folder].
    $path = Join-Path $installers $Name
    # Windows PowerShell turns redirected stderr into errors; keep them as output lines.
    $ErrorActionPreference = 'Continue'
    $output = & powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $path localhost false @Arguments 2>&1
    $code = $LASTEXITCODE
    $ErrorActionPreference = 'Stop'
    $errors = @($output | Where-Object { "$_" -match '^\s*(ERROR|FATAL|CRITICAL)\b' })
    foreach ($line in $output) { Write-Output "    | $line" }
    Assert-Condition ($code -eq 0) "$Name exits with 0 (got $code)"
    Assert-Condition ($errors.Count -eq 0) "$Name prints no ERROR lines"
}

function Get-RecallLine {
    if (-not (Test-Path -LiteralPath $recallBat)) { return @() }
    return @(Get-Content -LiteralPath $recallBat | Where-Object { $_ -notmatch '^\s*$' -and $_ -notmatch '^\s*@echo\s+off\s*$' })
}

function Get-LineIndex {
    param(
        [Parameter(Mandatory = $true)]
        [AllowEmptyCollection()]
        [string[]]$Lines,

        [Parameter(Mandatory = $true)]
        [string]$Pattern
    )

    for ($i = 0; $i -lt $Lines.Count; $i++) {
        if ($Lines[$i] -match $Pattern) { return $i }
    }
    return -1
}

function Assert-RecallOrder {
    param(
        [Parameter(Mandatory = $true)]
        [string]$BackgroundPattern,

        [Parameter(Mandatory = $true)]
        [string]$BackgroundName,

        [Parameter(Mandatory = $true)]
        [string]$AbsentPattern,

        [Parameter(Mandatory = $true)]
        [string]$AbsentName
    )

    Assert-Condition (Test-Path -LiteralPath $recallBat) 'av_config_recall.bat exists'
    $lines = Get-RecallLine
    $display = Get-LineIndex -Lines $lines -Pattern $displayPattern
    $audio = Get-LineIndex -Lines $lines -Pattern $audioPattern
    $background = Get-LineIndex -Lines $lines -Pattern $BackgroundPattern
    Assert-Condition ($display -ge 0) 'display recall is in av_config_recall.bat'
    Assert-Condition ($audio -gt $display) 'audio recall runs after display recall'
    Assert-Condition ($background -gt $audio) "$BackgroundName runs after audio recall"
    Assert-Condition ((@($lines | Where-Object { $_ -match $BackgroundPattern })).Count -eq 1) "$BackgroundName runs once"
    Assert-Condition ((Get-LineIndex -Lines $lines -Pattern $AbsentPattern) -lt 0) "$AbsentName is not in av_config_recall.bat"
    foreach ($name in $dedicatedBats) {
        Assert-Condition (-not (Test-Path -LiteralPath (Join-Path $startupFolder $name))) "$name was merged and removed"
    }
}

function Add-InstallerStartupBat {
    # What InstallDisplayConfig.ps1 and InstallAudioDeviceCmdlets.ps1 leave in Startup.
    Copy-Item -LiteralPath (Join-Path $localScripts 'run_recall_display_config.bat') -Destination (Join-Path $startupFolder 'cts_display_startup.bat')
    Copy-Item -LiteralPath (Join-Path $localScripts 'run_recall_audio_config.bat') -Destination (Join-Path $startupFolder 'cts_audio_startup.bat')
}

try {
    $script:Scenario = 'New deployment'
    Write-Output "Scenario: $($script:Scenario)"
    Initialize-TestTarget
    Add-InstallerStartupBat
    Invoke-RepoScript -Name 'InstallWallpaperOverlay.ps1' -Arguments @($profileFolder)
    Assert-Condition (Test-Path -LiteralPath (Join-Path $startupFolder 'cts_wallpaper_startup.bat')) 'the installer writes cts_wallpaper_startup.bat'
    Assert-Condition (Test-Path -LiteralPath (Join-Path $ctsFolder 'apply_wallpaper_overlay.ps1')) 'the renderer is copied to C:\ProgramData\CTS'
    Assert-Condition (Test-Path -LiteralPath (Join-Path $ctsFolder 'WallpaperOverlay\wallpaper_overlay.json')) 'the config is copied to C:\ProgramData\CTS\WallpaperOverlay'
    Invoke-RepoScript -Name 'Cleanup.ps1'
    Assert-RecallOrder -BackgroundPattern $wallpaperPattern -BackgroundName 'Wallpaper Overlay' -AbsentPattern $bgInfoPattern -AbsentName 'BGInfo'

    $script:Scenario = 'Switch from BGInfo'
    Write-Output "Scenario: $($script:Scenario)"
    Initialize-TestTarget
    # A PC that already runs BGInfo through an earlier deployment of this system.
    Set-Content -LiteralPath $recallBat -Encoding ASCII -Value @(
        '@echo off',
        'Powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File C:\ProgramData\CTS\recall_display_config.ps1',
        '',
        'Powershell.exe -NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File C:\ProgramData\CTS\recall_audio_config.ps1',
        '',
        $bgInfoLine)
    Set-Content -LiteralPath (Join-Path $ctsFolder 'Bginfo64.exe') -Value 'stand-in' -Encoding ASCII
    # A .bgi is binary but holds the wallpaper path as text; InstallBGInfo.ps1 copied that image to CTS.
    [System.IO.File]::WriteAllBytes((Join-Path $ctsFolder 'layout.bgi'), [byte[]](@(0, 1, 2) + [System.Text.Encoding]::ASCII.GetBytes('C:\Temp\old_background.jpg') + @(0, 0)))
    Set-Content -LiteralPath (Join-Path $ctsFolder 'old_background.jpg') -Value 'image' -Encoding ASCII
    Set-Content -LiteralPath (Join-Path $ctsFolder 'unrelated.jpg') -Value 'image' -Encoding ASCII
    Invoke-RepoScript -Name 'InstallWallpaperOverlay.ps1' -Arguments @($profileFolder)
    Invoke-RepoScript -Name 'Cleanup.ps1'
    Assert-RecallOrder -BackgroundPattern $wallpaperPattern -BackgroundName 'Wallpaper Overlay' -AbsentPattern $bgInfoPattern -AbsentName 'BGInfo'
    Assert-Condition (-not (Test-Path -LiteralPath (Join-Path $ctsFolder 'Bginfo64.exe'))) 'Bginfo64.exe is removed'
    Assert-Condition (-not (Test-Path -LiteralPath (Join-Path $ctsFolder 'layout.bgi'))) 'the .bgi is removed'
    Assert-Condition (-not (Test-Path -LiteralPath (Join-Path $ctsFolder 'old_background.jpg'))) 'the image the .bgi names is removed'
    Assert-Condition (Test-Path -LiteralPath (Join-Path $ctsFolder 'unrelated.jpg')) 'other images are kept'

    $script:Scenario = 'Go back to BGInfo'
    Write-Output "Scenario: $($script:Scenario)"
    # Continues from the previous scenario. InstallBGInfo.ps1 needs the real BGInfo,
    # so this places the Startup bat it writes, then runs the real Cleanup.
    Set-Content -LiteralPath (Join-Path $startupFolder 'cts_bginfo_startup.bat') -Encoding ASCII -Value @('@echo off', $bgInfoLine)
    Invoke-RepoScript -Name 'Cleanup.ps1'
    Assert-RecallOrder -BackgroundPattern $bgInfoPattern -BackgroundName 'BGInfo' -AbsentPattern $wallpaperPattern -AbsentName 'Wallpaper Overlay'
}
catch {
    $script:Failures.Add("$($script:Scenario): $($_.Exception.Message)")
    Write-Output "ERROR: $($_.Exception.Message)"
}
finally {
    Initialize-TestTarget
    Remove-Item -LiteralPath $ctsFolder -Recurse -Force -ErrorAction SilentlyContinue
}

if ($script:Failures.Count -gt 0) {
    Write-Output ''
    Write-Output "ERROR: $($script:Failures.Count) check(s) failed:"
    foreach ($failure in $script:Failures) { Write-Output "  $failure" }
    exit 1
}
Write-Output ''
Write-Output 'INFO: All login setup checks passed.'
exit 0
