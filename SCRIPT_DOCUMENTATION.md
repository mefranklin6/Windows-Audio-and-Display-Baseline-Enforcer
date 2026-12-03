# Script Documentation

Learn exactly what each feature and script does, and how to deploy individual scripts without the app.

## Individual Script Deployment Method

This method is best used for testing or very small deployments. With this method, there is no additional setup or dependencies required. Simply run the PowerShell script you need from the `installer_scripts` folder. When prompted for a target PC, provide a remote hostname or `localhost` to install locally.

It also may be possible to load or modify these scripts for use in Intune or other management programs.

See [Individual Scripts](#individual-scripts) for details about what each script does.

## Individual Scripts

The below can either be deployed by the main deployment script, or can be run individually against either the localhost or a remote PC with WinRM.

### Audio Device Cmdlets Installer

Installs a custom fork of [AudioDeviceCmdlets](https://github.com/mefranklin6/AudioDeviceCmdlets), which is maintained specifically for this system. (Thank you to all of those who made AudioDeviceCmdlets possible!)

It performs the following:

1. Installs the fork of AudioDeviceCmdlets.
2. Installs a local script to save audio settings (I/O devices, recording/playback volume, and mute states).
3. Installs a startup script that recalls saved settings at user login. If no settings are saved, no action is taken.
4. Writes a log to `C:\ProgramData\CTS\AudioDeviceStartup.log`.

#### AudioDeviceCmdlets Usage

If you are installing multiple tools and running `Cleanup.ps1` last, continue to the [Cleanup section](#cleanup-script). If you are only installing AudioDeviceCmdlets, the installer places `SAVE_AUDIO_SETTINGS.bat` on the desktop. Configure audio devices/levels as desired, then run that file to save the configuration.

### DisplayConfig Installer

Installs a fork of [`DisplayConfig`](https://github.com/mefranklin6/DisplayConfig), created by [MartinGC94](https://github.com/MartinGC94). The fork is maintained specifically for this system.

It performs the following:

1. Installs a pinned `DisplayConfig` module version from GitHub release assets.
2. Copies display save/recall scripts to `C:\ProgramData\CTS`.
3. Installs a startup launcher at `C:\ProgramData\Microsoft\Windows\Start Menu\Programs\Startup\cts_display_startup.bat`.
4. Prints a prompt to run the display profile save script after installation.

#### DisplayConfig Usage

If you are installing multiple tools and running `Cleanup.ps1` last, continue to the [Cleanup section](#cleanup-script), otherwise follow the below steps:

- After install, run `C:\ProgramData\CTS\run_display_config_save_profile.bat` on the target machine to capture a known-good display profile.
- The save script stores the display layout in `display_config_profile.xml` and each display's scaling in `display_scale_profile.xml`.
- On future logins, the startup script recalls the saved layout, then the saved scaling. Profiles saved without scaling recall only the layout. Save the profile again to add scaling.

### BGInfo Installer (legacy)

This installer deploys Sysinternals [BGInfo](https://learn.microsoft.com/en-us/sysinternals/downloads/bginfo) assets from the repo and configures startup execution.

It performs the following:

1. Copies the discovered BGInfo executable, config, and background image to `C:\ProgramData\CTS`.
2. Installs startup launcher `cts_bginfo_startup.bat` in the Windows Startup folder.
3. Replaces the BGInfo config each run to keep the deployed profile current.

#### BGInfo Usage (legacy)

- Place the required BGInfo assets in a directory under `BGInfo`, then select that directory in the app.
- That folder must contain exactly one [`BGInfo64.exe`](https://download.sysinternals.com/files/BGInfo.zip), exactly one `.bgi` file, and exactly one supported image file (`.jpg`, `.jpeg`, `.png`, `.bmp`, or `.gif`). You can keep multiple folders for different backgrounds and styles, but only the folder selected in the app is deployed.
- Turn on **Install BGInfo** in the app only for deployments where you want BGInfo applied at login. BGInfo and Wallpaper Overlay cannot both be enabled.

### Wallpaper Overlay Installer

Wallpaper Overlay writes information over the desktop wallpaper at login, such as who is logged in and the PC's asset or service tag. It's built into this system, so there's nothing extra to download: the renderer is a single PowerShell script that uses only what ships with Windows.

- Design your wallpaper in the app with a live preview. Drag text where you want it, resize it, type directly on the wallpaper, and see exactly what the target PCs will show.
- Text stays readable over busy photos: give it an outline, softly blur the picture behind it, or put it on a see-through box.
- Each user's wallpaper is drawn once and only redrawn when something changes, so logins stay fast.
- Layouts are plain JSON files that are easy to review and keep in source control.

It performs the following:

1. Validates the layout folder.
2. Copies the layout and background image to `C:\ProgramData\CTS\WallpaperOverlay`, and the renderer to `C:\ProgramData\CTS`.
3. Installs startup launcher `cts_wallpaper_startup.bat` in the Windows Startup folder.
4. Removes BGInfo from the target if it was previously deployed. See [Switching from BGInfo](docs/switching-from-bginfo.md).

#### Wallpaper Overlay Usage

1. In the app, open **Settings** and select the designer button next to **Wallpaper overlay folder**.
2. Choose a background image or a solid color, then add and arrange your text. Text placed at the bottom of the screen is kept above the taskbar, which is presumed to be at the bottom. Select the keyboard button in the designer to see all mouse and keyboard shortcuts.
3. Select **Save** and choose a folder for the layout. Folders under `WallpaperOverlay` in the repo are not tracked by git.
4. Turn on **Install Wallpaper Overlay** and deploy.

A neutral starter layout is in [`examples/wallpaper_overlay`](examples/wallpaper_overlay/wallpaper_overlay.json). The installed app copies it to `%APPDATA%\Windows Audio and Display Baseline Enforcer Orchestrator\WallpaperOverlay\example`.

#### Fields

Text can include fields such as `{UserName}` or `{ComputerName}`, which are filled in on each PC at login:

| Source | What it reads |
| --- | --- |
| Built-in value | `UserName`, `UserDomain`, `UserUpn`, `ComputerName`, `MachineDomain`, `IPv4Address`, `OSCaption`, `OSBuild`, `BiosSerialNumber` (service tag / serial), `Manufacturer`, `Model`, `BootTime`, `RenderDate` |
| Registry value | One value from `HKLM` or `HKCU`, read-only. Useful for site-specific values such as an asset tag. Paste a key from Registry Editor or browse for it. |
| Environment variable | Any environment variable, such as `USERDNSDOMAIN` |

Each field can have fallback text to show when the value is missing. Use **Test read on this PC** in the designer to check your fields.

#### How Wallpaper Overlay applies per user

The renderer runs at every login after display recall, so the screen resolution is already correct. If nothing has changed since the user's last login, it exits without redrawing. Otherwise it draws a new wallpaper and applies it to all monitors.

Each user's wallpaper and log (`apply.log`) are stored in `%LOCALAPPDATA%\CTS\WallpaperOverlay`. They are kept out of `%TEMP%` so temp cleanup can't leave a black desktop.

#### Wallpaper Overlay Security and Compatibility

- Layouts are data only. Nothing in them is executed. Registry access is read-only and limited to `HKLM` and `HKCU`.
- **AppLocker / WDAC:** if PowerShell runs in Constrained Language Mode, the renderer can't draw. It logs an `ERROR` naming the script to allow and changes nothing.
- A Group Policy desktop wallpaper setting overrides the overlay. The renderer logs a warning when one is set.
- Uninstalling leaves each user's current wallpaper in place so their desktop doesn't turn black.

### Cleanup Script

If more than one script was executed per machine, make sure `Cleanup.ps1` runs after the installers. This script consolidates installer artifacts into a single `SAVE_AV_SETTINGS.bat` file on the Public Desktop to save both audio and display settings, and creates one optimized startup script to recall saved settings in the proper order. This script will also apply your BGInfo or Wallpaper Overlay settings if specified.

The `SAVE_AV_SETTINGS.bat` file is placed on the Public Desktop, requires admin rights, and self-destructs after running. For edits or reruns, a persistent copy is stored in `C:\ProgramData\CTS`.

#### Cleanup Results

- Consolidates separate startup launchers into one ordered startup batch file.
- Preserves display recall before audio recall and BGInfo or Wallpaper Overlay execution.
- Keeps either BGInfo or Wallpaper Overlay, never both. The one in the latest deployment is kept.
- Removes the standalone `SAVE_AUDIO_SETTINGS.bat` desktop file when settings are consolidated into `SAVE_AV_SETTINGS.bat`.
- Stores persistent recall-first launchers batch files and SAVE_AV_SETTINGS.bat in `C:\ProgramData\CTS`.

### Shortcut Installer Script

Adds `Log Out` and `Reboot` shortcuts to the public desktop, which recall proper AV settings before proceeding. These shortcuts require all of the above scripts except the BGInfo and Wallpaper Overlay scripts to already be installed.

### Uninstall Script

Removes all shortcuts, cmdlets, files, and settings from the target PC.
