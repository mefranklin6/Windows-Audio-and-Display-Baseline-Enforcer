import 'dart:io';

/// The module versions the installer scripts pin. They are read from the
/// scripts themselves so the app can never disagree with what it deploys.
class PinnedModuleVersions {
  const PinnedModuleVersions({this.audioDeviceCmdlets, this.displayConfig});

  /// `$AudioDeviceCmdletsVersion` in InstallAudioDeviceCmdlets.ps1, or null
  /// when it could not be read.
  final String? audioDeviceCmdlets;

  /// `$Version` in InstallDisplayConfig.ps1, or null when it could not be
  /// read.
  final String? displayConfig;
}

final RegExp _audioDeviceCmdletsPinPattern = RegExp(
  r'''^\s*\$AudioDeviceCmdletsVersion\s*=\s*['"]([^'"]+)['"]''',
  multiLine: true,
);

final RegExp _displayConfigPinPattern = RegExp(
  r'''^\s*\$Version\s*=\s*['"]([^'"]+)['"]''',
  multiLine: true,
);

String? parseAudioDeviceCmdletsPin(String script) =>
    _audioDeviceCmdletsPinPattern.firstMatch(script)?.group(1)?.trim();

String? parseDisplayConfigPin(String script) =>
    _displayConfigPinPattern.firstMatch(script)?.group(1)?.trim();

Future<PinnedModuleVersions> readPinnedModuleVersions(
  String projectRoot,
) async {
  Future<String?> read(String script, String? Function(String) parse) async {
    try {
      final file = File(
        '$projectRoot${Platform.pathSeparator}installer_scripts'
        '${Platform.pathSeparator}$script',
      );
      return parse(await file.readAsString());
    } on FileSystemException {
      return null;
    }
  }

  final results = await Future.wait([
    read('InstallAudioDeviceCmdlets.ps1', parseAudioDeviceCmdletsPin),
    read('InstallDisplayConfig.ps1', parseDisplayConfigPin),
  ]);
  return PinnedModuleVersions(
    audioDeviceCmdlets: results[0],
    displayConfig: results[1],
  );
}

/// Normalizes a module version for comparison the way PowerShell compares
/// `[version]` values: an optional `v` prefix is ignored and trailing zero
/// parts don't matter, so `3.3`, `3.3.0` and `v3.3` are equal.
String normalizeModuleVersion(String version) {
  var text = version.trim();
  if (text.startsWith('v') || text.startsWith('V')) text = text.substring(1);
  final parts = text.split('.');
  final numbers = <int>[];
  for (final part in parts) {
    final value = int.tryParse(part);
    if (value == null) return text.toLowerCase();
    numbers.add(value);
  }
  while (numbers.length > 1 && numbers.last == 0) {
    numbers.removeLast();
  }
  return numbers.join('.');
}

/// True only when exactly one version of the module is installed and it is
/// the pinned version. Several installed versions count as not pinned even
/// when one of them is the pin.
bool isAtPinnedVersion(List<String> installedVersions, String pin) {
  // MonitorTarget.ps1 already lists each installed version once, so two
  // entries mean two module folders on the PC.
  return installedVersions.length == 1 &&
      normalizeModuleVersion(installedVersions.single) ==
          normalizeModuleVersion(pin);
}
