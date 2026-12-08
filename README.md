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

> Optional: This system can also write information over the desktop wallpaper at login with the built-in [Wallpaper Overlay](#wallpaper-overlay-installer), or with Sysinternals [BGInfo](https://learn.microsoft.com/en-us/sysinternals/downloads/bginfo) (legacy). Is often used to display support contact information, asset tags, serial numbers, and who is currently logged in.

### App-Based Deployment and Scanning

Use the included Windows App on your admin workstation to deploy and scan this project with minimal permissions, dependencies, and hassle. No SCCM, Intune, programming languages, or other device management systems are needed and no agents are installed.

#### Main View

![image of home screen](/images/app_image.png)

#### Choosing Targets

Pick the PCs to deploy to, scan, or uninstall from any of these sources:

- A targets file, with one hostname per line
- A list typed directly into the app
- An Active Directory OU, read again each time you run an operation, so new PCs are picked up automatically. Optionally include sub-OUs, skip disabled computers, and filter by name (e.g. `RM101-*`). No RSAT needed; the app reads AD with your Windows sign-in.
- Beta: Device members of a Microsoft Entra ID group. Turn this on in Settings. Requires the `Microsoft.Graph.Authentication` PowerShell module on the admin workstation.

Use "Preview" to see which PCs a directory source returns, and "Copy to targets file" to save them as a regular targets file.

#### Optional Wallpaper Designer

![image of wallpaper designer](/images/wallpaper_designer.png)

### Modular Architecture

This system is modular, so you can choose which features and installers to deploy. You can either directly run scripts under `\installer_scripts` , or use the recommended Windows Flutter app to install and scan a selected set of scripts across multiple computers.

See [Script Documentation](/SCRIPT_DOCUMENTATION.md) for details and how to deploy individual scripts without the app.

### Requirements

If you plan on deploying remotely, make sure your workstation has the proper permissions and WinRM is working by running the below in PowerShell:

`Test-WSMan -ComputerName <name of a remote PC>`

## Quickstart: Precompiled Install Wizard (recommended)

1. Open the [latest GitHub Release](https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer/releases/latest).
2. Download and run `Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator-<version>-Setup.exe`

***...and that's it! If this method works for you, feel free to stop reading here and start using the app. Make sure to check out [post deployment steps](#post-deployment-steps) to save your known-good settings after deployment.***

Note: This method will likely trigger a Windows Smart Screen warning, but you can safely proceed to run the program. If you don't trust the .exe or if you want to bypass Smart Screen altogether, you can follow the instructions below to compile your own exe from source.

## Quickstart: Compile the App yourself (optional)

See [Developer Quickstart](/DEVELOPER_QUICKSTART.md) for instructions on how to compile the app from source if you wish to do so.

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

- If using the precompiled .exe, Windows may show a Smart Screen warning. If you don't trust the executable, you can bypass this warning by [compiling the program yourself from source](/DEVELOPER_QUICKSTART.md), or even use the old Python CLI found in [v2.1.0](https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer/releases/tag/v2.1.0).

- Can't use an app / don't have admin rights on your deployment workstation? You can use the old Python deployment method in [v2.1.0](https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer/releases/tag/v2.1.0) Download the source and follow the readme instructions.

- Deploying to localhost: If you want to deploy the system to the same PC running the app, you'll need to run the app 'As Admin' and select `localhost` as the target.

### PowerShell execution policy

The app runs its bundled, unsigned PowerShell scripts with a process-only
`Bypass`. This applies only to the child PowerShell process and does not change
the workstation's persistent execution policy. The app checks the effective
policy before deployment, scan, or uninstall operations and stops with an
actionable error if organizational Group Policy enforces `AllSigned` or
`Restricted`. Those policies cannot be overridden by the app; an administrator
must permit the scripts for the app to operate.

## AI Disclosure

The Powershell scripts that are the core of the backend, and the old Python orchestrator files that became the basis for the app, were either developed before AI became useful, or AI was used as a tool with strict human review. These are the files that actually modify the PC's, and they have been thoroughly tested and reviewed. These systems have been in-production without issue.

The new front-end GUI, (App) was almost entirely 'vibe coded', but tested, and the parts that touch anything important were reviewed manually. Front-end, aesthetic, and UX elements are developed quickly by prompting AI, and these less important aspects are not as strictly reviewed. AI has also developed integration tests for changes to the GUI.

Late 2026 update: Wow, AI has gotten to be very good now. We were having issues with BGInfo working correctly, and AI was able to replace it with a new Wallpaper designer and rendering engine. The rendering engine was reviewed for any obvious issues, but much of it is beyond me.

## Data and Privacy

This is a privacy-first project. No telemetry data is collected from usage of this system. The app uses internet access only to check for and download an update on launch and when requested. The one exception is the optional, off-by-default Beta Entra ID target source: when you turn it on and use it, the app reads group and device names from Microsoft Graph with read-only permissions. Internet access is required on target computers only during install as they install cmdlets from Github sources that are controlled by the author of this project.

## Security

The open-source projects that are installed as part of Audio and Display recall are forks of their upstream projects, and are specifically maintained for this system to ensure compatibility and prevent supply chain attacks. These projects were audited, and Github Advanced Security features have been enabled. Updates to the upstream projects are added after both human and CI/CD testing and review are completed.

The system is built around leveraging existing security controls that are already in your environment.
For example, to deploy the project to remote computers, the app user essentially has to be local admin on the remote PC's and within a network that allows connecting to those remote PC's.

The app and system do not grant the user or system any additional rights or capabilities that they did not already have.

The optional Wallpaper Designer installs a rendering script that can gather information about PC's its' deployed to, including the currently logged-in user, environmental variables, and registry values. This information is gathered only when an admin has used the designer to display these values on the wallpaper. This is the same workflow as Microsoft's own SysInternals BGInfo, which has been used for decades. Displaying the currently logged-in user is actually a requirement set by Chico's Information Security department to ensure users will log out anyone who forgot to do so.

## Release Changelog

### v3.8.0

8 December 2026

- New feature: Active Directory OU target source. Browse to an OU, optionally include sub-OUs, skip disabled computers, and filter by name. The OU is read again for every deployment, scan, uninstall, backup, and restore.
- New feature (Beta): Entra ID group target source, enabled in Settings. Untested against a live tenant.
- Preview the PCs a directory source returns, and copy them into the targets file

### v3.7.1

4 December 2026

- New feature: Color eyedropper in Wallpaper Designer
- Minor UI and readability improvements

### v3.7.0

4 December 2026

- Bugfix: Installer scripts ignored the orchestrator's `false` standalone flag and re-pinged each PC, so a busy network caused false "not reachable" failures during mass deployments
- The updater shows the release notes for the new version
- "Monitor" is renamed to "Scan" throughout the app, since it's a one-time, read-only check of each PC
- Deployment progress and scan results can be collapsed to a one-line summary
- New scan filters: "AudioDeviceCmdlets Not Pinned Version" and "DisplayConfig Not Pinned Version". A PC matches when it has more than one version installed or the wrong one.
- The PC details window flags module versions that don't match the pinned version
- "Rescan selected" rescans the PCs in the current filter and updates them in place. After "Redeploy selected", a prompt offers to rescan those PCs.
- Large deployments and scans no longer slow the app down. The detailed log stays fast with tens of thousands of lines and no longer shows every line twice.
- Commands that hang are stopped after a time limit, and Stop ends the PowerShell processes it started
- Maximum concurrent targets is limited to 64

### v3.6.1

3 December 2026

- Pin DisplayConfig to a specific version. This will remove other versions on a re-deploy
- Bugfix: Issue when trying to view audio settings in the GUI when PC has no recording device

### v3.6.0

3 December 2026

- Bump DisplayConfig version to 6.1.0 to enable scaling recall. Thanks MartinGC94!
- Display recall restores each display's scaling (for example 125% or 150%) along with the layout. Save the display settings again on each PC to capture scaling.
- Display configuration in monitoring shows each display's saved scaling
- Configuration backup and restore include saved display scaling

### v3.5.0

3 December 2026

- Add Wallpaper Designer, a built-in alternative to BGInfo with a visual designer, outlined text, and fast per-user logins
- Deploying Wallpaper Overlay replaces an existing BGInfo deployment. BGInfo is still available.
- Monitoring reports Wallpaper Overlay status, with a "Missing Wallpaper Overlay Deployment" filter
- Cleanup the readme and add additional details
- Will properly use semantic versioning going forward. Oops!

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
