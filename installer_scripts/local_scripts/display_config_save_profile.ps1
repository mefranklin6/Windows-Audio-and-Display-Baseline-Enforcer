Import-Module DisplayConfig
Get-DisplayConfig | Export-Clixml C:\ProgramData\CTS\display_config_profile.xml

# Scaling uses a different Windows API than Get-DisplayConfig, so it is saved to its own file.
# Remove an old scale profile when none can be read, so recall never applies scaling from a previous layout.
$scaleProfilePath = 'C:\ProgramData\CTS\display_scale_profile.xml'
$scales = @(Get-DisplayScale -ErrorAction SilentlyContinue)
if ($scales.Count -gt 0) {
    $scales | Export-Clixml $scaleProfilePath
}
else {
    Remove-Item -LiteralPath $scaleProfilePath -Force -ErrorAction SilentlyContinue
}
