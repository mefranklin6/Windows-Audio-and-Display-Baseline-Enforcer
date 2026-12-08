# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

## What this is

A system that restores a known-good audio and display configuration on shared Windows PCs (classrooms, conference rooms, kiosks) at login and logout. It has two layers:

1. **PowerShell backend** (`installer_scripts/`, `utility_scripts/`). These scripts change target PCs, either locally or remotely over WinRM. They are mature, production-tested, and were reviewed by hand. Treat changes here conservatively.
2. **Flutter Windows GUI** (`deployment_orchestrator_app/`). It orchestrates the PowerShell scripts across many target PCs and handles deployment, monitoring, uninstall, config backup/restore, log viewing, reporting and self-update.

## Commands

All Flutter commands run from `deployment_orchestrator_app/`:

```powershell
flutter pub get
flutter run -d windows                      # dev run; locates scripts from the repo automatically
dart format lib test
flutter analyze
flutter test                                # all tests (CI runs this on PRs to main and tag builds)
$env:CTS_POWERSHELL_TESTS = '1'; flutter test test/integration   # opt-in: real PowerShell, renderer read-only modes
flutter test test/native_orchestrator_test.dart          # single file
flutter test test/native_orchestrator_test.dart --plain-name "<test name>"   # single test
flutter build windows --release --dart-define APP_VERSION=1.2.3
```

Package the installer locally (requires Inno Setup, run after a release build):

```powershell
$repoRoot = (Resolve-Path ..).Path
$releaseDir = (Resolve-Path .\build\windows\x64\runner\Release).Path
iscc.exe "/DAppVersion=1.0.0" "/DSourceDir=$releaseDir" "/DRepoRoot=$repoRoot" "/DOutputDir=$repoRoot\dist" ..\installer\windows-setup.iss
```

PowerShell is linted by PSScriptAnalyzer in CI (`.github/workflows/powershell.yml`) on pushes and PRs to main. `.github/workflows/test.yml` runs the app tests, the opt-in renderer tests, and `tests/powershell/Test-StartupBatch.ps1`, which runs the real overlay installer and Cleanup on the disposable runner. That script changes `C:\ProgramData`, so it refuses to run outside GitHub Actions without `-DisposableMachine`. To check locally: `Invoke-ScriptAnalyzer -Path . -Recurse`.

Releases: pushing a tag `vMAJOR.MINOR.PATCH` triggers `.github/workflows/build-windows.yml`. It tests, builds with `APP_VERSION` set from the tag, packages with `installer/windows-setup.iss`, and publishes a GitHub Release with a SHA-256 checksum. The `pubspec.yaml` version is not the source of truth. `update_checker.dart` reads `APP_VERSION` (default `1.0.0`). Release notes live in the "Release Changelog" section of the root `README.md`. The workflow copies the matching `### vX.Y.Z` section into the GitHub Release body, and the in-app updater shows that body. Add the changelog entry before tagging; without one, the release falls back to GitHub's generated notes.

## Architecture

### How the app drives PowerShell

- `lib/native_orchestrator.dart` is the core engine, and it has no UI. `NativeOrchestrator.deploy/monitor/uninstall` run targets concurrently up to `maxWorkers` using `_parallelMap`. Each target gets its own `powershell.exe -NoLogo -NoProfile -NonInteractive -ExecutionPolicy Bypass -File <script> ...` child process, with the working directory set to `projectRoot`.
- All process launches go through the `CommandExecutor` interface. Tests inject a `FakeCommandExecutor` (see `test/native_orchestrator_test.dart`) that records calls and returns canned `CommandResult`s, so tests never run real PowerShell. The exception is `test/integration/`, which is skipped unless `CTS_POWERSHELL_TESTS=1`. Keep new process calls behind this interface.
- Before every operation, `verifyPowerShellExecutionPolicy()` checks the effective execution policy. An `AllSigned` or `Restricted` policy set by GPO raises `PowerShellExecutionPolicyException`. The app never changes the persistent policy.
- **Deploy sequence per target:** ping, then a WinRM check (`Invoke-Command {1}`, skipped for `localhost`), then the scripts below in this fixed order. Disabled scripts are skipped:
  1. `InstallAudioDeviceCmdlets.ps1`
  2. `InstallDisplayConfig.ps1`
  3. `InstallBGInfo.ps1` (legacy) or `InstallWallpaperOverlay.ps1`; the app enables only one
  4. `Cleanup.ps1` (always runs)
  5. `AddShortcuts.ps1`
- **Installer script calling convention:** `<script> <PC> false [bgInfoFolder | wallpaperOverlayFolder]`. The second positional argument is the string `"true"`/`"false"` for `$standalone`, a holdover from the old Python orchestrator. When it is `"false"`, the orchestrator has already done the ping.
- **Script output protocol:** the orchestrator parses each stdout/stderr line for a leading `DEBUG|INFO|WARNING|WARN|ERROR|FATAL|CRITICAL` prefix, optionally followed by `:` or `-`. These lines drive per-script and per-PC severity in the UI. Unprefixed stderr lines count as ERROR, and a non-zero exit code is an error. Scripts should emit `Write-Output "INFO: ..."` / `"WARNING: ..."` / `"ERROR: ..."`.
- **Monitoring:** `utility_scripts/MonitorTarget.ps1 -ComputerName <pc>` must print a single compressed JSON object as its **last stdout line**. Dart decodes it and adds local deployment, backup and uninstall records from `historyRoot`.
- **Target sources** (`enum TargetSource` in `main.dart`): file, direct entry, Active Directory OU, and Beta Entra ID group (hidden unless `entra_id_enabled` is set in Settings). Every operation gets its targets from `_resolveOperationTargets()`; `targetsOverride` (redeploy/rescan selected) bypasses it. The directory sources are live: they are queried again on every operation. `lib/target_directory.dart` runs `utility_scripts/QueryActiveDirectory.ps1` (ADSI, no RSAT) and `utility_scripts/QueryEntraId.ps1` (the Microsoft.Graph.Authentication module, never installed by the app). Both scripts are read-only and print one JSON object with an `ok` field on their last stdout line. Returned names are filtered by the same hostname rules as target files. The pickers are in `lib/directory_pickers.dart`. Widget tests inject `directoryExecutor`.
- Audio/display config viewing, editing and backup/restore (`audio_configuration.dart`, `display_configuration.dart`, `configuration_backup.dart`) read and write target files directly over the admin share `\\<pc>\C$\ProgramData\CTS`, not over WinRM.

### PowerShell side

- Every installer imports `installer_scripts/shared/SharedHelpers.psm1`. It provides `Test-IsLocalComputer` and `Invoke-LocalOrRemote`, which run a script block locally or via `Invoke-Command`, plus retrying file writes and copies. Use `Invoke-LocalOrRemote` so each script works for both `localhost` and remote targets.
- Everything deployed to a target lives in `C:\ProgramData\CTS`. Logs go to `C:\ProgramData\CTS\*.log`.
- `installer_scripts/local_scripts/` holds the files copied onto targets: save/recall scripts and the `.bat` launchers. Each installer drops its own Startup-folder `.bat`. `Cleanup.ps1` then merges them into one ordered `av_config_recall.bat`: display recall first, then audio, then BGInfo or Wallpaper Overlay (only one is kept; the one installed in the current deployment wins). It also merges the save scripts into `SAVE_AV_SETTINGS.bat` on the Public Desktop.
- AudioDeviceCmdlets and DisplayConfig are installed from **project-maintained forks**, pinned by version, from GitHub release assets (for example `$Version = '6.1.0'` in `InstallDisplayConfig.ps1`). This pinning is a deliberate supply-chain control. Don't switch to PSGallery or upstream.
- **Wallpaper Overlay** (BGInfo replacement): `installer_scripts/local_scripts/apply_wallpaper_overlay.ps1` renders `wallpaper_overlay.json` (data only, schema v1) at login, with a per-user fingerprint cache in `%LOCALAPPDATA%\CTS\WallpaperOverlay`. Its `-PreviewOutput`, `-ResolveFieldsOnly`, `-ValidateOnly` and `-Serve` modes change nothing; the app's designer (`wallpaper_designer.dart`) and `InstallWallpaperOverlay.ps1` use them. `-Serve` is the designer's long-running preview process: it reads `request.json` from the app's temp folder and answers in `response_<id>.txt`, because Windows PowerShell 5.1 never receives stdin when a Dart process starts it. The app talks to it through the `BackgroundProcess` interface, so tests fake it. Validation rules exist in both the script and `lib/wallpaper_overlay.dart` and must stay in sync. Targets and admin PCs run Windows PowerShell 5.1.
- Saving settings must happen in a logged-in, local console session. RDP and headless sessions are not supported by the underlying modules.

### Flutter app layout

- `lib/main.dart` (~6k lines) holds the whole UI and app state: deployment, monitoring and uninstall pages, dialogs, and report models (`DeploymentReport`, `MonitoringReport`, and others). Logic that can be tested without widgets is pulled out into the other `lib/*.dart` files.
- **Project root resolution:** a source build walks up from the CWD or the executable to find a directory containing `utility_scripts\MonitorTarget.ps1`, `installer_scripts/` and `deployment_orchestrator_app\pubspec.yaml`. An installed build uses `%APPDATA%\Windows Audio and Display Baseline Enforcer Orchestrator`, where the Inno installer copies `installer_scripts`, `utility_scripts` and `targets.txt`. The binaries go to Program Files. The "Application files" setting can override this.
- Settings are stored in `%APPDATA%\...\settings.json` via `SettingsStore` (`app_settings.dart`). Data paths such as history and backup folders can be shared, for example on an SMB share.
- Only the Windows platform matters. Analysis excludes the other platform folders.
- `ACCESSIBILITY.md` lists commitments for WCAG 2.2 AA / Section 508: semantic labels, live regions, no color-only status, and 44–48px targets. Widget tests cover 200% text scaling. Keep these intact when changing the UI.

## Project constraints

- No telemetry or tracking, ever. The app goes online only to check for and download updates, and to reach Microsoft Graph when the user has turned on the off-by-default Beta Entra ID target source and is using it. Targets go online only during install, to fetch the pinned modules.
- Target files are UTF-8 with one hostname per line. Blank lines and lines starting with `#` are ignored.
