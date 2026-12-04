import 'dart:io';

import 'package:deployment_orchestrator_app/pinned_modules.dart';
import 'package:flutter_test/flutter_test.dart';

void main() {
  test('reads the pins from the real installer scripts', () async {
    // Tests run from deployment_orchestrator_app; the scripts are one level up.
    final repoRoot = Directory.current.parent.path;
    final pins = await readPinnedModuleVersions(repoRoot);

    final audioScript = await File(
      '$repoRoot/installer_scripts/InstallAudioDeviceCmdlets.ps1',
    ).readAsString();
    final displayScript = await File(
      '$repoRoot/installer_scripts/InstallDisplayConfig.ps1',
    ).readAsString();
    expect(pins.audioDeviceCmdlets, isNotNull);
    expect(pins.displayConfig, isNotNull);
    expect(
      audioScript,
      contains("\$AudioDeviceCmdletsVersion = '${pins.audioDeviceCmdlets}'"),
    );
    expect(displayScript, contains("\$Version = '${pins.displayConfig}'"));
  });

  test('returns null pins when the scripts are missing', () async {
    final empty = await Directory.systemTemp.createTemp('cts_pins_');
    addTearDown(() => empty.delete(recursive: true));

    final pins = await readPinnedModuleVersions(empty.path);

    expect(pins.audioDeviceCmdlets, isNull);
    expect(pins.displayConfig, isNull);
  });

  test('parses pins with either quote style and ignores other variables', () {
    expect(
      parseAudioDeviceCmdletsPin('\$AudioDeviceCmdletsVersion = "3.4"\n'),
      '3.4',
    );
    expect(
      parseDisplayConfigPin(
        "\$DisplayVersion = '1.0'\n    \$Version = 'v6.2.0'\n",
      ),
      'v6.2.0',
    );
    expect(parseDisplayConfigPin('no pin here'), isNull);
  });

  test('normalizes versions like PowerShell compares them', () {
    expect(normalizeModuleVersion('3.3'), '3.3');
    expect(normalizeModuleVersion('3.3.0'), '3.3');
    expect(normalizeModuleVersion('v6.1.0'), '6.1');
    expect(normalizeModuleVersion('6.1.0.0'), '6.1');
    expect(normalizeModuleVersion('6.10'), '6.10');
  });

  test(
    'is pinned only with exactly one installed version equal to the pin',
    () {
      expect(isAtPinnedVersion(['6.1.0'], '6.1.0'), isTrue);
      expect(isAtPinnedVersion(['3.3'], '3.3.0'), isTrue);
      expect(isAtPinnedVersion(['6.0.1'], '6.1.0'), isFalse);
      expect(isAtPinnedVersion(['6.1.0', '6.0.1'], '6.1.0'), isFalse);
      expect(isAtPinnedVersion(['7.0.0', '6.1.0'], '6.1.0'), isFalse);
      expect(isAtPinnedVersion([], '6.1.0'), isFalse);
    },
  );
}
