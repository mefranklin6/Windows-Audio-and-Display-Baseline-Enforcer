# Windows-Audio-and-Display-Baseline-Enforcer

A deterministic audio and display baseline enforcement system for shared Windows PCs.

## Overview

### Target Audience

- Administrators of shared computers installed in conference rooms, classrooms, or similar environments.
- Admins or owners of computers installed as part of complex AV systems, including home theaters.
- Admins or owners of computers used as kiosks or digital signage.

This system is in-production at California State University Chico, and multiple other institutions have at least expressed interest in adoption. The total amount of systems this project is deployed to is unknown, as adding telemetry or tracking is not something that will ever be added to this project.

### Goals

This system is designed to keep audio and display configuration stable and predictable.

- Prevent Windows from selecting the wrong audio devices or display configuration.
- Prevent Windows from "guessing" or defaulting to last connected device/configuration state by deterministically recalling known-good settings at login and logout.
- Prevent AV configuration drift caused by Windows updates.
- Allow users to temporarily make custom audio/display changes, then restore a standard configuration for the next user.

Windows and users often change audio and display configuration in shared environments. This system restores a known-good baseline at login and logout.

> Optional: This system can also write information over the desktop wallpaper at login with the built-in [Wallpaper Overlay](#wallpaper-overlay-installer), or with Sysinternals [BGInfo](https://learn.microsoft.com/en-us/sysinternals/downloads/bginfo) (legacy). This is useful for showing who is logged in and for displaying asset or service tag information that helps users submit support tickets.

### App-Based Deployment and Monitoring

Use the included Windows App to deploy and monitor this project with minimal permissions, dependencies, and hassle. No SCCM, Intune, programming languages, or other device management systems are needed.

![image of app](/images/app_image.png)

### Modular Architecture

This system is modular, so you can choose which features and installers to deploy. You can either directly run scripts under `\installer_scripts` , or use the recommended Windows Flutter app to install and monitor a selected set of scripts across multiple computers.

### Requirements

If you plan on deploying remotely, make sure your workstation has the proper permissions and WinRM is working by running the below in PowerShell:

`Test-WSMan -ComputerName <name of a remote PC>`

## Quickstart: Precompiled Install Wizard (recommended)

1. Open the [latest GitHub Release](https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer/releases/latest).
2. Download and run `Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator-<version>-Setup.exe`

***...and that's it! If this method works for you, feel free to stop reading here and start using the app. Make sure to check out [post deployment steps](#post-deployment-steps) to save your known-good settings after deployment.***

Note: This method will likely trigger a Windows Smart Screen warning, but you can safely proceed to run the program. If you don't trust the .exe or if you want to bypass Smart Screen altogether, you can follow the instructions below to compile your own exe from source.

### Compile the app yourself (optional)

Use this path when you want a local release build from source. It requires Git, the Flutter SDK, Visual Studio with the Desktop development with C++ workload, and a clone of this repository.

```powershell
git clone https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer.git
cd .\Windows-Audio-and-Display-Baseline-Enforcer\deployment_orchestrator_app
flutter pub get
flutter build windows --release
```

The compiled bundle is written to `deployment_orchestrator_app\build\windows\x64\runner\Release`. Keep `Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator.exe`, the DLLs, the `data` directory, and the other generated files together. Also keep the bundle inside the repository or place `installer_scripts`, `utility_scripts`, and `BGInfo` beside it; the Flutter executable alone is not a portable build.

Official tagged builds use [the Windows build workflow](.github/workflows/build-windows.yml) and [the Inno Setup definition](installer/windows-setup.iss) to package the complete bundle and PowerShell files into one downloadable installer.

### Develop and test the app

Use this path when changing the Dart UI, orchestration code, PowerShell scripts, or tests. After cloning the repository and installing the build prerequisites, run:

```powershell
cd .\deployment_orchestrator_app
flutter pub get
flutter run -d windows
```

Before submitting changes, format and validate the project:

```powershell
dart format lib test
flutter analyze
flutter test
```

Development builds locate `installer_scripts` and `utility_scripts` from the repository automatically. See the [app README](deployment_orchestrator_app/README.md) for additional implementation and runtime details.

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
- On future logins, the startup script recalls that saved display profile.

### BGInfo Installer

This installer deploys Sysinternals [BGInfo](https://learn.microsoft.com/en-us/sysinternals/downloads/bginfo) assets from the repo and configures startup execution.

It performs the following:

1. Copies the discovered BGInfo executable, config, and background image to `C:\ProgramData\CTS`.
2. Installs startup launcher `cts_bginfo_startup.bat` in the Windows Startup folder.
3. Replaces the BGInfo config each run to keep the deployed profile current.

#### BGInfo Usage

- Place the required BGInfo assets in a directory under `BGInfo`, then select that directory in the app.
- That folder must contain exactly one [`BGInfo64.exe`](https://download.sysinternals.com/files/BGInfo.zip), exactly one `.bgi` file, and exactly one supported image file (`.jpg`, `.jpeg`, `.png`, `.bmp`, or `.gif`). You can keep multiple folders for different backgrounds and styles, but only the folder selected in the app is deployed.
- Turn on **Install BGInfo** in the app only for deployments where you want BGInfo applied at login. BGInfo and Wallpaper Overlay cannot both be enabled.

![bginfo desktop example](/images/bginfo.png)

### Wallpaper Overlay Installer

Wallpaper Overlay is the built-in replacement for BGInfo. It draws text over a background image (or a solid color) and sets the result as each user's wallpaper at login. It needs no third-party executable: the renderer is a single PowerShell script that uses only what ships with Windows PowerShell 5.1.

Compared with BGInfo it adds:

- **Text outlines.** Each line can have a different-color outline, so text stays readable over busy photos.
- **A designer in the app**, with a live preview drawn by the same renderer the target computers run.
- **Per-user caching.** The wallpaper is rendered once per user and redrawn only when something changes.
- **A plain JSON layout** (`wallpaper_overlay.json`) that you can review, diff and keep in source control.

`InstallWallpaperOverlay.ps1` performs the following:

1. Validates the profile folder with the renderer itself.
2. Copies the layout and its background image to `C:\ProgramData\CTS\WallpaperOverlay`, and the renderer to `C:\ProgramData\CTS\apply_wallpaper_overlay.ps1`.
3. Installs the startup launcher `cts_wallpaper_startup.bat`, which `Cleanup.ps1` merges into the login sequence after display and audio recall.
4. Removes a previous BGInfo deployment from the target, if there is one (see [Upgrading from BGInfo](#upgrading-from-bginfo)).

#### Wallpaper Overlay Usage

1. In the app, open **Settings** and select the designer button next to **Wallpaper overlay folder**.
2. Choose a background image or a solid color, add fields, and lay out text blocks. The preview updates as you type. Use **Test read on this PC** to check registry and built-in values.
3. Select **Save** and choose a profile folder (for example under `WallpaperOverlay`, which is not tracked by git). The folder holds `wallpaper_overlay.json` and the background image.
4. Turn on **Install Wallpaper Overlay** and deploy.

A neutral starter profile is in [`examples/wallpaper_overlay`](examples/wallpaper_overlay/wallpaper_overlay.json). The installed app copies it to `%APPDATA%\Windows Audio and Display Baseline Enforcer Orchestrator\WallpaperOverlay\example`.

#### Fields

Text can include fields such as `{UserName}`. Each field reads one value on the target computer, in the signed-in user's session:

| Source | What it reads |
| --- | --- |
| Built-in value | `UserName`, `UserDomain`, `UserUpn`, `ComputerName`, `MachineDomain`, `IPv4Address`, `OSCaption`, `OSBuild`, `BiosSerialNumber` (service tag / serial), `Manufacturer`, `Model`, `BootTime`, `RenderDate` |
| Registry value | One value from `HKLM` or `HKCU`, opened read-only, in the 64-bit or 32-bit view. Useful for site-specific values such as an asset tag. |
| Environment variable | Any environment variable, such as `USERDNSDOMAIN` |

Each field has optional text to show when the value is empty or missing.

#### How Wallpaper Overlay applies per user

The renderer runs from the all-users Startup folder at every login, after display recall, so the screen resolution is already correct. It then:

1. Resolves the fields and reads the primary screen's resolution.
2. Computes a fingerprint of the layout, the background image, the resolved values, the resolution and the renderer version.
3. If the fingerprint matches the user's last render and that render is still the wallpaper, it exits without drawing anything. Otherwise it draws a new image and sets it as the wallpaper in Fill mode, which also covers other monitors.

Renders and a log (`apply.log`) are kept in `%LOCALAPPDATA%\CTS\WallpaperOverlay` for each user. They are not kept in `%TEMP%`, so temp cleanup can't leave a black desktop. A new profile, a changed asset tag or a resolution change triggers a fresh render. A field such as `BootTime` or `RenderDate` changes regularly, so a layout that uses it is redrawn when its value changes.

Other approaches were considered:

- **Active Setup** runs once per user, but before display recall, so it can render at the wrong resolution. It also never refreshes when a value changes.
- **A scheduled task** at logon needs remote task registration and doesn't fit the single ordered startup script.

#### Wallpaper Overlay security and compatibility

- The launcher is a `.bat` that runs `powershell.exe -ExecutionPolicy Bypass -File`, like the other recall scripts.
- The layout is data only. Nothing in it is executed or evaluated. Registry access is read-only and limited to `HKLM` and `HKCU`. Built-in values come from a fixed list. The background must be a plain file name next to the layout.
- Hashing uses the FIPS-compliant SHA-256 provider.
- **AppLocker / WDAC:** if PowerShell runs in Constrained Language Mode, the renderer cannot draw. It logs an `ERROR` that names the script to allow, and changes nothing. Execution policy bypass does not affect this.
- A Group Policy desktop wallpaper setting overrides the overlay; the renderer logs a warning when one is set.
- **Uninstall** removes the startup launcher and `C:\ProgramData\CTS`. Each user's last render is left in place so their current wallpaper doesn't turn black.

#### Upgrading from BGInfo

PCs already deployed with BGInfo switch over with one deployment. BGInfo settings are not converted; build a new layout in the designer.

1. Create and save a layout in the designer.
2. Turn on **Install Wallpaper Overlay**. This turns off **Install BGInfo**.
3. Deploy to the existing PCs. If audio and display are already set up, leave **Audio recall** and **Display recall** off. `Cleanup.ps1` always runs and keeps the existing recall steps.
4. On each target, the installer removes `cts_bginfo_startup.bat`, `Bginfo64.exe`, the `.bgi` file, and the background image that the `.bgi` refers to. `Cleanup.ps1` replaces the BGInfo step in `av_config_recall.bat` with the overlay. Per-user leftovers such as `%TEMP%\BGInfo.bmp` are harmless and are replaced at each user's next login.
5. Use the **Missing Wallpaper Overlay Deployment** monitoring filter to find PCs that still need the change.

To roll back, turn on **Install BGInfo** and deploy again; `Cleanup.ps1` replaces the overlay step with BGInfo.

### Cleanup Script

If more than one script was executed per machine, make sure `Cleanup.ps1` runs after the installers. This script consolidates installer artifacts into a single `SAVE_AV_SETTINGS.bat` file on the Public Desktop to save both audio and display settings, and creates one optimized startup script to recall saved settings in the proper order. This script will also apply your BGInfo or Wallpaper Overlay settings if specified.

The `SAVE_AV_SETTINGS.bat` file is placed on the Public Desktop, requires admin rights, and self-destructs after running. For edits or reruns, a persistent copy is stored in `C:\ProgramData\CTS`.

#### Cleanup Results

- Consolidates separate startup launchers into one ordered startup batch file.
- Preserves display recall before audio recall, then BGInfo or Wallpaper Overlay.
- Keeps only one of BGInfo and Wallpaper Overlay: the one installed in the current deployment replaces the other.
- Removes the standalone `SAVE_AUDIO_SETTINGS.bat` desktop file when settings are consolidated into `SAVE_AV_SETTINGS.bat`.
- Stores persistent recall-first launchers batch files and SAVE_AV_SETTINGS.bat in `C:\ProgramData\CTS`.

### Shortcut Installer Script

Adds `Log Out` and `Reboot` shortcuts to the public desktop, which recall proper AV settings before proceeding. These shortcuts require all of the above scripts except the BGInfo and Wallpaper Overlay scripts to already be installed. The wallpaper is not redrawn before logout or reboot.

### Uninstall Script

Removes all shortcuts, cmdlets, files, and settings from the target PC.

## Post-Deployment Steps

Regardless of what method you used to deploy this system, any deployment that features setting recall with drop a `SAVE_x_SETTINGS.bat` (named differently depending on which features were deployed) on the target PC's Public Desktops. Once deployment is complete, a technician needs to locally verify target PC settings are correct, then run this file to save the known-good settings.

***Important: Running the save script should be done locally while logged into the PC.***

Why?

- Extra chance to confirm all settings are proper
- Ensures the PC is in high-power mode and we can enumerate all devices
- Ensures that the save script will work, as RDP or other headless sessions are not supported by underlying dependencies.

This file will self-destruct from the public desktop upon a successful save, but you can find a non-self destructing copy in `C:\ProgramData\CTS\`. You can re-run the script to save any new settings. Note that ProgramData is by default a hidden folder, so it is best to copy and paste the file path in File Explorer.

To prevent unauthorized users from saving incorrect settings, this file requires local admin rights. If you don't have local admin rights on the target computer, you can edit the file and remove these lines to disable the requirement:

```cmd
net session >nul 2>&1
if %errorlevel% neq 0 (
  Powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
  exit /b
)
```

## Notes

- The startup script is fast and lightweight, but Windows may take several seconds after login to execute Startup-folder items. Users may also briefly see a blank command prompt window (which is immediately minimized) before the saved settings are applied.
- It is best practice to hide the power options in the start menu and direct users to the `Reboot` and `Log Out` desktop shortcuts so AV settings are recalled at logout.
- If using the precompiled .exe, Windows may show a Smart Screen warning. If you don't trust the executable, you can bypass this warning and [compile the program yourself from source](#compile-the-app-yourself-optional).
- Can't use an app / don't have admin rights on your deployment workstation? You can use the old Python deployment method in [v2.1.0](https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer/releases/tag/v2.1.0) Download the source and follow the readme instructions.
- Deploying to localhost: If you want to deploy the system to the same PC running the app, you'll need to run the app 'As Admin' and select `localhost` as the target.

### PowerShell execution policy

The app runs its bundled, unsigned PowerShell scripts with a process-only
`Bypass`. This applies only to the child PowerShell process and does not change
the workstation's persistent execution policy. The app checks the effective
policy before deployment, monitoring, or uninstall operations and stops with an
actionable error if organizational Group Policy enforces `AllSigned` or
`Restricted`. Those policies cannot be overridden by the app; an administrator
must permit the scripts for the app to operate.

## AI Disclosure

The Powershell scripts that are the core of the backend, and the old Python orchestrator files that became the basis for the app, were either developed before AI became useful, or AI was used as a tool with strict human review. These are the files that actually modify the PC's, and they have been thoroughly tested and reviewed. These systems have been in-production without issue.

The new front-end GUI, or 'App' was almost entirely 'vibe coded', but tested, and the parts that touch anything important were reviewed manually. Front-end, aesthetic, and UX elements are developed quickly by prompting AI, and these less important aspects are not as strictly reviewed. AI has also developed integration tests for changes to the GUI.

## Data and Privacy

This is a privacy-first project. No telemetry data is collected from usage of this system. The app uses internet access only to check for and download an update when requested. Internet access is required on target computers only during install as they install cmdlets from Github trusted sources.

## Security

The open-source projects that are installed as part of Audio and Display recall are forks of their upstream projects, and are specifically maintained for this system to ensure compatibility and prevent supply chain attacks. These projects were audited, and Github Advanced Security features have been enabled. Updates to the upstream projects are added after both human and CI/CD testing and review are completed.

The system is built around leveraging existing security controls that are already in your environment.
For example, to deploy the project to remote computers, the app user essentially has to be local admin on the remote PC's and within a network that allows connecting to those remote PC's.

## Release Changelog

### Unreleased

- Add Wallpaper Overlay, a built-in replacement for Sysinternals BGInfo. Text can have a different-color outline, layouts are made in a new Wallpaper designer with a live preview, and the wallpaper is rendered once per user and refreshed only when something changes.
- Deploying Wallpaper Overlay removes an existing BGInfo deployment from the target. BGInfo remains available as a legacy option; only one of the two can be enabled.
- Monitoring reports Wallpaper Overlay status, with a new "Missing Wallpaper Overlay Deployment" filter.

### v3.4.3

5 October 2026

- Improve batch backup performance
- Batch backup and restore operations now have 'do this for all' options
- Error reports during backup and restore are now grouped for readability

### v3.4.2

29 September 2026

- Added log size and retention management, historical log viewer, log report builder, log and report exporting.

### v3.3.2

- Improvements to app updating, including checking on launch and automatic re-launch.

### v3.3.1

28 September 2026

- Add download link for SysInternal's BGInfo wherever it is mentioned.

### v3.3.0

28 September 2026

#### New Features

- Ability to backup and restore configuration files
- Ability to specify data paths, including support for multi-user environments where everyone is using the same data locations (like a SMB file share)
- Ability to perform operations on a single PC from the PC detail window
- In-App updating

#### Improvements

- Improved audio device recall when windows re-enumerates the device and prepends numbers to the device name.
- Improved install and uninstall process
- Increased compatibility with systems that have hardened PowerShell Execution Policies
- Cleanup UI
- Errors now result in popups instead of snack bars

#### Bug Fixes

- Fixed 'Search for device' bug where multiple devices were being grouped together
- 'Search for device' now only searches active devices
- Handle viewing and editing audio config files that were saved before v1.1.1 (before mute states were recorded)

### v3.2.2

21 September 2026

- Fix the ability to deploy to localhost

### v3.2.1

18 September 2026

- Fix view audio config details when PC has no recording device

### v3.2.0

18 September 2026

- Detailed view of display and audio config in monitoring
- Ability to edit audio config in GUI or the raw JSON
- Ability to search for a device in monitoring
- Export PDF or CSV or monitoring report
- View the PC's Audio Log file from the app

### v3.1.1

18 September 2026

- Allow for setting the BGInfo folder from any valid location

### v3.1.0

17 September 2026

- Refinements to the installation and uninstallation process
- Consistent use of naming in the app

### v3.0.0b

17 September 2026 Beta

- Major changes: Configuration, deployment, and monitoring are now achieved through a GUI app, significantly reducing complexity and hassle on administrators and reducing the barrier to entry.

#### New features that the app brings

- One-click installation and configuration
- Monitoring with built-in retry
- Batch Uninstalling
- Development tests
- Update checking
- Log filtering
- Reporting
- Ability to use multiple target files

### v2.0.3

8 June 2026

- Add uninstaller utility script
- Internal refactor: desktop shortcut creation is its' own script now.
- Update the readme, including changes made previously

### v2.0.1

1 June 2026

- Bugfix error in BGInfo recall script
- Change default value of BGINFO_INSTALL to False in config example and add context.

### v2.0.0

4 May 2026

- Backwards incompatible change: Move feature flags and script-specific parameters to a shared configuration file (removed in a later app release).
- Bump DisplayConfig version to 6.0.1
- Modify `Reboot` and `Log Out` shortcuts to instantly display the user a message saying they will be logged out shortly.

### v1.1.1

10 April 2026

- Bug fix: record null value for audio levels if device does not exist (like no recording device)
- Harden: Elevate audio save script to admin if not already
- Harden: audio level recall. Check if value is non-numeric first.

### v1.1.0

27 March 2026

- Added changelog
- New feature: Add `Reboot` and `Log Out` shortcuts, which recall saved Audio and Display settings first.

### v1.0.0

26 March 2026

- Initial feature-complete release
