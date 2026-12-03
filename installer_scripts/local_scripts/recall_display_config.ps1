Import-Module DisplayConfig
Import-Clixml C:\ProgramData\CTS\display_config_profile.xml | Use-DisplayConfig -UpdateAdapterId

# Scaling is applied after the layout, because display IDs refer to the active displays.
# Profiles saved before scaling recall existed have no scale file and keep the user's current scaling.
$scaleProfilePath = 'C:\ProgramData\CTS\display_scale_profile.xml'
if (Test-Path -LiteralPath $scaleProfilePath -PathType Leaf) {
    Import-Clixml $scaleProfilePath | Set-DisplayScale -ErrorAction Continue
}
