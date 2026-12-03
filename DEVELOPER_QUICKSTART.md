# Developer Quickstart

Use this information if you wish to contribute to development, or if you want to compile the app locally to bypass Windows Smarts Screen warnings or restrictions.

## Compile the app yourself (optional)

Use this path when you want a local release build from source. It requires Git, the Flutter SDK, Visual Studio with the Desktop development with C++ workload, and a clone of this repository.

```powershell
git clone https://github.com/mefranklin6/Windows-Audio-and-Display-Baseline-Enforcer.git
cd .\Windows-Audio-and-Display-Baseline-Enforcer\deployment_orchestrator_app
flutter pub get
flutter build windows --release
```

The compiled bundle is written to `deployment_orchestrator_app\build\windows\x64\runner\Release`. Keep `Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator.exe`, the DLLs, the `data` directory, and the other generated files together. Also keep the bundle inside the repository or place `installer_scripts`, `utility_scripts`, and `BGInfo` beside it; the Flutter executable alone is not a portable build.

Official tagged builds use [the Windows build workflow](.github/workflows/build-windows.yml) and [the Inno Setup definition](installer/windows-setup.iss) to package the complete bundle and PowerShell files into one downloadable installer.

## Develop and test the app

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
