import 'dart:convert';
import 'dart:io';

import 'package:material_ui/material_ui.dart';
import 'package:flutter/semantics.dart';
import 'package:flutter/services.dart';
import 'package:flutter_test/flutter_test.dart';

import 'package:deployment_orchestrator_app/app_settings.dart';
import 'package:deployment_orchestrator_app/configuration_backup.dart';
import 'package:deployment_orchestrator_app/main.dart';
import 'package:deployment_orchestrator_app/log_management.dart';
import 'package:deployment_orchestrator_app/native_orchestrator.dart';
import 'package:deployment_orchestrator_app/registry_browser.dart';
import 'package:deployment_orchestrator_app/update_checker.dart';
import 'package:deployment_orchestrator_app/wallpaper_designer.dart';
import 'package:deployment_orchestrator_app/wallpaper_overlay.dart';

class MemorySettingsStore implements SettingsStore {
  MemorySettingsStore([Map<String, dynamic>? initial])
    : value = initial == null ? null : Map.of(initial);

  Map<String, dynamic>? value;

  @override
  Future<Map<String, dynamic>?> load() async => value;

  @override
  Future<void> save(Map<String, dynamic> settings) async {
    value = Map.of(settings);
  }
}

/// Answers QueryActiveDirectory.ps1 and QueryEntraId.ps1 with canned JSON.
class FakeDirectoryExecutor implements CommandExecutor {
  FakeDirectoryExecutor({Map<String, Object>? computers})
    : computers =
          computers ??
          {
            'ok': true,
            'computers': ['RM101-01', 'RM101-02'],
            'disabledSkipped': 1,
          };

  final Map<String, Object> computers;
  final List<List<String>> calls = [];

  @override
  bool get isCancelled => false;

  @override
  void cancel() {}

  @override
  Future<CommandResult> run(
    String executable,
    List<String> arguments, {
    required String workingDirectory,
    Duration? timeout,
  }) async {
    calls.add(arguments);
    final mode = arguments[arguments.indexOf('-Mode') + 1];
    final Object json = switch (mode) {
      'ListOus' => {
        'ok': true,
        'domain': 'example.edu',
        'base': arguments.contains('-SearchBase')
            ? arguments[arguments.indexOf('-SearchBase') + 1]
            : 'DC=example,DC=edu',
        'children': [
          {'dn': 'OU=Rooms,DC=example,DC=edu', 'name': 'Rooms', 'kind': 'ou'},
        ],
      },
      'ListGroups' => {
        'ok': true,
        'groups': [
          {'id': 'g1', 'name': 'Kiosks'},
        ],
      },
      _ => computers,
    };
    return CommandResult(exitCode: 0, stdout: jsonEncode(json));
  }
}

DeploymentOrchestratorApp testApp({
  DirectoryPicker? directoryPicker,
  TargetFilePicker? targetFilePicker,
  TargetFileLoader? targetFileLoader,
  WebUrlLauncher? webUrlLauncher,
  UpdateChecker? updateChecker,
  BgInfoAssetValidator? bgInfoAssetValidator,
  WallpaperOverlayValidator? wallpaperOverlayValidator,
  WallpaperRendererFactory? wallpaperRendererFactory,
  SettingsStore? settingsStore,
  LogCleaner? logCleaner,
  CommandExecutor? directoryExecutor,
}) {
  return DeploymentOrchestratorApp(
    directoryExecutor: directoryExecutor,
    directoryPicker: directoryPicker,
    targetFilePicker: targetFilePicker,
    targetFileLoader: targetFileLoader ?? (_) async => 'PC-DEFAULT\n',
    webUrlLauncher: webUrlLauncher,
    updateChecker:
        updateChecker ??
        () async => const UpdateCheckResult(
          currentVersion: applicationVersion,
          latestVersion: applicationVersion,
          releaseUrl: releasesPageUrl,
          downloadUrl: null,
        ),
    bgInfoAssetValidator: bgInfoAssetValidator,
    wallpaperOverlayValidator: wallpaperOverlayValidator,
    wallpaperRendererFactory: wallpaperRendererFactory,
    settingsStore: settingsStore ?? MemorySettingsStore(),
    logSummaryReader: (_) async =>
        const LogStorageSummary(bytes: 0, fileCount: 0),
    logCleaner:
        logCleaner ??
        (_, {olderThan}) async => const LogCleanupResult(
          deletedFiles: 0,
          deletedBytes: 0,
          failedFiles: 0,
        ),
  );
}

// A 1x1 transparent PNG, so preview tests can decode a real image.
// (Written by System.Drawing; every chunk checksum is valid.)
const _tinyPng = <int>[
  0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, //
  0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00,
  0x01, 0x73, 0x52, 0x47, 0x42, 0x00, 0xAE, 0xCE, 0x1C, 0xE9, 0x00, 0x00,
  0x00, 0x04, 0x67, 0x41, 0x4D, 0x41, 0x00, 0x00, 0xB1, 0x8F, 0x0B, 0xFC,
  0x61, 0x05, 0x00, 0x00, 0x00, 0x09, 0x70, 0x48, 0x59, 0x73, 0x00, 0x00,
  0x0E, 0xC3, 0x00, 0x00, 0x0E, 0xC3, 0x01, 0xC7, 0x6F, 0xA8, 0x64, 0x00,
  0x00, 0x00, 0x0B, 0x49, 0x44, 0x41, 0x54, 0x18, 0x57, 0x63, 0x60, 0x00,
  0x02, 0x00, 0x00, 0x05, 0x00, 0x01, 0xAA, 0xD5, 0xC8, 0x51, 0x00, 0x00,
  0x00, 0x00, 0x49, 0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

/// Answers the execution policy check and preview renders without PowerShell.
class FakeRendererExecutor implements CommandExecutor {
  FakeRendererExecutor({this.layoutJson, this.registry = const {}});

  final List<List<String>> calls = [];

  /// Block layout printed after a preview, as the real renderer does.
  final String? layoutJson;

  /// `reg.exe query` output by key (Registry Editor form); others are missing.
  final Map<String, String> registry;

  /// How many text blocks each preview was asked to draw.
  final List<int> previewBlockCounts = [];

  @override
  bool get isCancelled => false;

  @override
  void cancel() {}

  @override
  Future<CommandResult> run(
    String executable,
    List<String> arguments, {
    required String workingDirectory,
    Duration? timeout,
  }) async {
    calls.add(arguments);
    if (executable == 'reg.exe') {
      final listing = registry[arguments[1]];
      return listing == null
          ? const CommandResult(
              exitCode: 1,
              stderr:
                  'ERROR: The system was unable to find the specified '
                  'registry key or value.',
            )
          : CommandResult(exitCode: 0, stdout: listing);
    }
    final output = arguments.indexOf('-PreviewOutput');
    if (output >= 0) {
      final config = File(arguments[arguments.indexOf('-ConfigPath') + 1]);
      previewBlockCounts.add(
        ((jsonDecode(config.readAsStringSync()) as Map)['blocks'] as List)
            .length,
      );
      File(arguments[output + 1]).writeAsBytesSync(_tinyPng);
      return CommandResult(
        exitCode: 0,
        stdout: 'INFO: Preview written\n${layoutJson ?? ''}',
      );
    }
    return const CommandResult(exitCode: 0);
  }
}

/// Removes a designer test's temp folder. A preview read can still be in
/// flight when the test ends, holding the image file open; its steps run on
/// the test's fake clock, so pump between attempts to let it finish and close
/// the file.
Future<void> _deleteWorkFolder(WidgetTester tester, Directory work) async {
  await tester.pumpWidget(const SizedBox.shrink());
  for (var attempt = 0; ; attempt++) {
    final error = await tester.runAsync(() async {
      try {
        if (await work.exists()) await work.delete(recursive: true);
        return null;
      } on FileSystemException catch (error) {
        await Future<void>.delayed(const Duration(milliseconds: 50));
        return error;
      }
    });
    if (error == null) return;
    if (attempt >= 40) throw error;
    await tester.pump(const Duration(milliseconds: 50));
  }
}

void main() {
  testWidgets('checks for an available update once on launch', (tester) async {
    var checks = 0;
    await tester.pumpWidget(
      testApp(
        updateChecker: () async {
          checks++;
          return const UpdateCheckResult(
            currentVersion: '1.0.0',
            latestVersion: '1.1.0',
            releaseUrl: releasesPageUrl,
            downloadUrl: null,
          );
        },
      ),
    );
    await tester.pump();
    await tester.pump();

    expect(checks, 1);
    expect(find.text('Update available'), findsOneWidget);
    expect(find.text('Open release'), findsOneWidget);
  });

  testWidgets('keeps a current startup update check silent', (tester) async {
    var checks = 0;
    await tester.pumpWidget(
      testApp(
        updateChecker: () async {
          checks++;
          return const UpdateCheckResult(
            currentVersion: '1.0.0',
            latestVersion: '1.0.0',
            releaseUrl: releasesPageUrl,
            downloadUrl: null,
          );
        },
      ),
    );
    await tester.pump();
    await tester.pump();

    expect(checks, 1);
    expect(find.text('You are up to date'), findsNothing);
  });

  testWidgets('shows scrollable release notes at 200 percent text', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 900);
    tester.view.devicePixelRatio = 1;
    tester.platformDispatcher.textScaleFactorTestValue = 2;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    addTearDown(tester.platformDispatcher.clearTextScaleFactorTestValue);
    final opened = <String>[];
    final notes = [
      '#### New Features',
      for (var i = 0; i < 40; i++) '- Improvement number $i',
    ].join('\n');

    await tester.pumpWidget(
      testApp(
        webUrlLauncher: (url) async => opened.add(url),
        updateChecker: () async => UpdateCheckResult(
          currentVersion: '1.0.0',
          latestVersion: '1.1.0',
          releaseUrl: 'https://example.test/release',
          downloadUrl: null,
          releaseNotes: notes,
        ),
      ),
    );
    await tester.pump();
    await tester.pump();

    expect(tester.takeException(), isNull);
    expect(find.text("What's new in 1.1.0"), findsOneWidget);
    expect(find.text('New Features'), findsOneWidget);
    expect(find.text('Improvement number 0'), findsOneWidget);
    final notesScroll = find.descendant(
      of: find.byKey(const Key('releaseNotes')),
      matching: find.byType(Scrollable),
    );
    await tester.scrollUntilVisible(
      find.text('Improvement number 39'),
      200,
      scrollable: notesScroll,
    );
    expect(find.text('Improvement number 39'), findsOneWidget);

    await tester.tap(find.byKey(const Key('viewReleaseOnGitHubButton')));
    await tester.pump();
    expect(opened, ['https://example.test/release']);
  });

  testWidgets('collapses and expands deployment progress', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();

    const placeholder = 'Target progress will appear when deployment starts.';
    final toggle = find.byKey(const Key('deploymentResultsToggle'));
    expect(find.text(placeholder), findsOneWidget);
    expect(find.byTooltip('Hide Deployment progress'), findsOneWidget);
    expect(tester.getSize(toggle).height, greaterThanOrEqualTo(48));

    await tester.ensureVisible(toggle);
    await tester.tap(toggle);
    await tester.pump();
    expect(find.text(placeholder), findsNothing);
    expect(find.byKey(const Key('deploymentResultsSummary')), findsOneWidget);
    expect(find.byTooltip('Show Deployment progress'), findsOneWidget);

    await tester.tap(toggle);
    await tester.pump();
    expect(find.text(placeholder), findsOneWidget);
  });

  test('merges re-monitored results into the report in place', () {
    MonitoringPcResult result(String pc, {bool online = true}) =>
        MonitoringPcResult.fromJson({'pc': pc, 'online': online});

    final existing = [result('PC-1'), result('PC-2'), result('PC-3')];
    final refreshed = [result('pc-2', online: false), result('PC-4')];

    final merged = mergeMonitoringResults(existing, refreshed);

    expect(merged.map((item) => item.pc), ['PC-1', 'pc-2', 'PC-3', 'PC-4']);
    expect(merged[1].online, isFalse);
    expect(identical(merged[0], existing[0]), isTrue);
  });

  testWidgets('applies the saved log retention policy on startup', (
    tester,
  ) async {
    Directory? cleanedDirectory;
    DateTime? appliedCutoff;
    final before = DateTime.now().subtract(const Duration(days: 30));

    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'log_retention_unit': 'days',
          'log_retention_amount': 30,
        }),
        logCleaner: (directory, {olderThan}) async {
          cleanedDirectory = directory;
          appliedCutoff = olderThan;
          return const LogCleanupResult(
            deletedFiles: 0,
            deletedBytes: 0,
            failedFiles: 0,
          );
        },
      ),
    );
    await tester.pump();
    await tester.pump();
    final after = DateTime.now().subtract(const Duration(days: 30));

    expect(cleanedDirectory?.path, endsWith('${Platform.pathSeparator}logs'));
    expect(appliedCutoff, isNotNull);
    expect(appliedCutoff!.isBefore(before), isFalse);
    expect(appliedCutoff!.isAfter(after), isFalse);
  });

  testWidgets('keeps logs indefinitely by default', (tester) async {
    var cleanupCalls = 0;

    await tester.pumpWidget(
      testApp(
        logCleaner: (directory, {olderThan}) async {
          cleanupCalls++;
          return const LogCleanupResult(
            deletedFiles: 0,
            deletedBytes: 0,
            failedFiles: 0,
          );
        },
      ),
    );
    await tester.pump();
    await tester.pump();

    expect(cleanupCalls, 0);
  });

  test('shows AV repair guidance only for missing configuration', () {
    expect(
      shouldShowMissingAvConfigurationHelp(
        MonitoringComponentStatus.missing,
        MonitoringComponentStatus.present,
      ),
      isTrue,
    );
    expect(
      shouldShowMissingAvConfigurationHelp(
        MonitoringComponentStatus.present,
        MonitoringComponentStatus.missing,
      ),
      isTrue,
    );
    expect(
      shouldShowMissingAvConfigurationHelp(
        MonitoringComponentStatus.notDeployed,
        MonitoringComponentStatus.unknown,
      ),
      isFalse,
    );
    expect(
      missingAvConfigurationHelp,
      r"Ensure that display and audio settings are proper, then run 'SAVE_AV_SETTINGS.bat' either on the public desktop or in C:\ProgramData\CTS",
    );
  });

  test('groups target operation issues by severity and message', () {
    final groups = groupTargetOperationIssues(const [
      TargetOperationIssue(
        pc: 'PC-002',
        severity: TargetOperationIssueSeverity.error,
        message: 'Target is offline or SMB is unavailable.',
      ),
      TargetOperationIssue(
        pc: 'PC-001',
        severity: TargetOperationIssueSeverity.error,
        message: 'Target is offline or SMB is unavailable.',
      ),
      TargetOperationIssue(
        pc: 'PC-003',
        severity: TargetOperationIssueSeverity.warning,
        message: 'Only audio configuration was backed up.',
      ),
    ]);

    expect(groups, hasLength(2));
    expect(groups.first.severity, TargetOperationIssueSeverity.error);
    expect(groups.first.pcs, ['PC-001', 'PC-002']);
    expect(groups.last.severity, TargetOperationIssueSeverity.warning);
    expect(groups.last.pcs, ['PC-003']);
  });

  test('normalizes target names in operation errors for grouping', () {
    expect(
      normalizeTargetOperationIssue(
        'PC-042',
        r'Access denied for \\PC-042\C$\ProgramData\CTS',
      ),
      r'Access denied for \\<target>\C$\ProgramData\CTS',
    );
  });

  test('offers batch restore modes only for multiple local configurations', () {
    expect(
      shouldOfferBatchRestoreModes(
        selectedTargetCount: 3,
        localConfigurationTargetCount: 2,
        onlyMissing: false,
      ),
      isTrue,
    );
    expect(
      shouldOfferBatchRestoreModes(
        selectedTargetCount: 1,
        localConfigurationTargetCount: 2,
        onlyMissing: false,
      ),
      isFalse,
    );
    expect(
      shouldOfferBatchRestoreModes(
        selectedTargetCount: 3,
        localConfigurationTargetCount: 1,
        onlyMissing: false,
      ),
      isFalse,
    );
    expect(
      shouldOfferBatchRestoreModes(
        selectedTargetCount: 3,
        localConfigurationTargetCount: 2,
        onlyMissing: true,
      ),
      isFalse,
    );
  });

  testWidgets('shows deployment configuration controls', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();

    expect(
      find.text('Windows Audio and Display Baseline Enforcer Orchestrator'),
      findsWidgets,
    );
    expect(find.byKey(const Key('audioRecallSwitch')), findsOneWidget);
    expect(find.byKey(const Key('displayRecallSwitch')), findsOneWidget);
    expect(find.byKey(const Key('bgInfoSwitch')), findsOneWidget);
    expect(find.byKey(const Key('shortcutsSwitch')), findsOneWidget);
    expect(find.byKey(const Key('deployButton')), findsOneWidget);
    expect(find.byKey(const Key('startMonitoringButton')), findsOneWidget);
    expect(find.byKey(const Key('uninstallButton')), findsOneWidget);
    expect(find.byKey(const Key('backupButton')), findsOneWidget);
    expect(find.byKey(const Key('restoreConfigButton')), findsOneWidget);
    expect(find.byIcon(Icons.monitor_heart_rounded), findsOneWidget);
    expect(find.byIcon(Icons.rocket_launch_rounded), findsOneWidget);
    expect(find.byType(TabBar), findsNothing);
    expect(find.byKey(const Key('projectRootField')), findsNothing);
    expect(find.byKey(const Key('bgInfoFolderField')), findsNothing);
    expect(find.byKey(const Key('workersField')), findsNothing);
    expect(find.byKey(const Key('outputText')), findsNothing);
    expect(find.byKey(const Key('logStorageCard')), findsOneWidget);
    expect(find.byKey(const Key('logStorageSummary')), findsOneWidget);
    expect(find.byKey(const Key('viewLogsButton')), findsOneWidget);
    expect(find.byKey(const Key('exportAllLogsButton')), findsOneWidget);
    expect(find.byKey(const Key('clearLogsButton')), findsOneWidget);
    expect(
      tester.getTopLeft(find.byKey(const Key('logStorageCard'))).dy,
      lessThan(tester.getTopLeft(find.text('Operations')).dy),
    );
    expect(
      tester.getTopLeft(find.byKey(const Key('logStorageCard'))).dx,
      greaterThan(
        tester.getTopLeft(find.byKey(const Key('targetSourceSelector'))).dx,
      ),
    );

    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    expect(find.byKey(const Key('projectRootField')), findsOneWidget);
    expect(find.byKey(const Key('pythonField')), findsNothing);
    expect(find.byKey(const Key('bgInfoFolderField')), findsOneWidget);
    expect(find.byKey(const Key('bgInfoFolderPickerButton')), findsOneWidget);
    expect(find.byKey(const Key('backupFolderField')), findsOneWidget);
    expect(find.byKey(const Key('backupFolderPickerButton')), findsOneWidget);
    expect(
      find.byKey(const Key('deploymentHistoryFolderField')),
      findsOneWidget,
    );
    expect(
      find.byKey(const Key('deploymentHistoryFolderPickerButton')),
      findsOneWidget,
    );
    final backupFolder = tester
        .widget<TextField>(find.byKey(const Key('backupFolderField')))
        .controller
        ?.text;
    expect(
      backupFolder,
      endsWith(
        '${Platform.pathSeparator}logs${Platform.pathSeparator}configuration_backups',
      ),
    );
    final historyFolder = tester
        .widget<TextField>(
          find.byKey(const Key('deploymentHistoryFolderField')),
        )
        .controller
        ?.text;
    expect(historyFolder, endsWith('${Platform.pathSeparator}logs'));
    expect(find.byKey(const Key('bgInfoHelpButton')), findsOneWidget);
    expect(find.byKey(const Key('defaultTargetsFileField')), findsOneWidget);
    expect(
      find.byKey(const Key('settingsTargetsFilePickerButton')),
      findsOneWidget,
    );
    expect(find.byKey(const Key('targetFileHelpButton')), findsOneWidget);
    expect(find.byKey(const Key('applicationFilesHelpButton')), findsOneWidget);
    expect(
      find.byKey(const Key('deploymentHistoryFolderHelpButton')),
      findsOneWidget,
    );
    expect(find.byKey(const Key('backupFolderHelpButton')), findsOneWidget);
    expect(find.byKey(const Key('workersField')), findsOneWidget);
    expect(find.byKey(const Key('logRetentionUnitField')), findsOneWidget);
    expect(find.byKey(const Key('logRetentionAmountField')), findsOneWidget);
    expect(
      tester
          .widget<DropdownButtonFormField<LogRetentionSetting>>(
            find.byKey(const Key('logRetentionUnitField')),
          )
          .initialValue,
      LogRetentionSetting.forever,
    );

    for (final key in [
      const Key('projectRootField'),
      const Key('deploymentHistoryFolderField'),
      const Key('backupFolderField'),
    ]) {
      expect(
        tester.widget<TextField>(find.byKey(key)).decoration?.helperText,
        isNull,
      );
    }

    final targetFilePicker = tester.widget<IconButton>(
      find.byKey(const Key('settingsTargetsFilePickerButton')),
    );
    expect((targetFilePicker.icon as Icon).icon, Icons.folder_open);

    await tester.tap(find.byKey(const Key('backupFolderHelpButton')));
    await tester.pumpAndSettle();
    expect(find.text(configurationBackupFolderHelp), findsOneWidget);
  });

  testWidgets('uses built-in feature defaults and an empty BGInfo folder', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();

    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('audioRecallSwitch')))
          .value,
      isTrue,
    );
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('displayRecallSwitch')))
          .value,
      isTrue,
    );
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('bgInfoSwitch')))
          .value,
      isFalse,
    );
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('shortcutsSwitch')))
          .value,
      isTrue,
    );

    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    final folderField = tester.widget<TextField>(
      find.byKey(const Key('bgInfoFolderField')),
    );
    expect(folderField.controller?.text, isEmpty);
    expect(folderField.readOnly, isTrue);
  });

  testWidgets('prompts for a BGInfo folder before enabling the feature', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    var pickerCalls = 0;
    String? selectedPath;
    String? launchedUrl;

    await tester.pumpWidget(
      testApp(
        directoryPicker: (initialDirectory) async {
          pickerCalls++;
          selectedPath = '$initialDirectory${Platform.pathSeparator}Classroom';
          return selectedPath;
        },
        bgInfoAssetValidator: (_) async => const BgInfoFolderValidation.valid(),
        webUrlLauncher: (url) async => launchedUrl = url,
      ),
    );
    await tester.pump();

    await tester.tap(find.byKey(const Key('bgInfoSwitch')));
    await tester.pumpAndSettle();
    expect(find.text('BGInfo folder'), findsOneWidget);
    expect(find.text(bgInfoFolderHelp), findsOneWidget);
    expect(find.text('Download BGInfo64.exe'), findsOneWidget);
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('bgInfoSwitch')))
          .value,
      isFalse,
    );

    await tester.tap(find.byKey(const Key('bgInfoFolderDownloadButton')));
    await tester.pump();
    expect(launchedUrl, bgInfoDownloadUrl);

    await tester.tap(find.byKey(const Key('bgInfoModalSelectButton')));
    await tester.pumpAndSettle();
    expect(pickerCalls, 1);
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('bgInfoSwitch')))
          .value,
      isTrue,
    );

    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('bgInfoFolderField')))
          .controller
          ?.text,
      selectedPath,
    );
    await tester.tap(find.byKey(const Key('bgInfoHelpButton')));
    await tester.pumpAndSettle();
    expect(find.text(bgInfoFolderHelp), findsOneWidget);
  });

  testWidgets('selects the BGInfo folder from Settings', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    final externalFolder = Directory(
      '${Directory.systemTemp.path}${Platform.pathSeparator}Auditorium',
    ).absolute;

    await tester.pumpWidget(
      testApp(
        directoryPicker: (_) async => externalFolder.path,
        bgInfoAssetValidator: (_) async => const BgInfoFolderValidation.valid(),
      ),
    );
    await tester.pump();
    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    await tester.tap(find.byKey(const Key('bgInfoFolderPickerButton')));
    await tester.pumpAndSettle();

    expect(
      tester
          .widget<TextField>(find.byKey(const Key('bgInfoFolderField')))
          .controller
          ?.text,
      externalFolder.path,
    );
  });

  testWidgets('keeps BGInfo disabled and explains invalid assets', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    String? launchedUrl;

    await tester.pumpWidget(
      testApp(
        directoryPicker: (initialDirectory) async =>
            '$initialDirectory${Platform.pathSeparator}Incomplete',
        bgInfoAssetValidator: (_) async => const BgInfoFolderValidation([
          'Add one BGInfo64.exe for the BGInfo executable.',
          'Add one .bgi file for the BGInfo configuration.',
          'Add one compatible image (.jpg, .jpeg, .png, .bmp, or .gif) for the BGInfo background image.',
        ]),
        webUrlLauncher: (url) async => launchedUrl = url,
      ),
    );
    await tester.pump();

    await tester.tap(find.byKey(const Key('bgInfoSwitch')));
    await tester.pumpAndSettle();
    await tester.tap(find.byKey(const Key('bgInfoModalSelectButton')));
    await tester.pumpAndSettle();

    expect(find.text('BGInfo folder needs attention'), findsOneWidget);
    expect(find.textContaining('Add one BGInfo64.exe'), findsOneWidget);
    expect(find.textContaining('Add one compatible image'), findsOneWidget);
    expect(
      find.byKey(const Key('bgInfoAssetErrorDownloadButton')),
      findsOneWidget,
    );
    await tester.tap(find.byKey(const Key('bgInfoAssetErrorDownloadButton')));
    await tester.pump();
    expect(launchedUrl, bgInfoDownloadUrl);
    expect(
      tester
          .widget<SwitchListTile>(find.byKey(const Key('bgInfoSwitch')))
          .value,
      isFalse,
    );
  });

  test('validates required BGInfo assets', () async {
    final folder = await Directory.systemTemp.createTemp('bginfo-validation-');
    addTearDown(() => folder.delete(recursive: true));

    final empty = await validateBgInfoFolder(folder);
    expect(empty.isValid, isFalse);
    expect(empty.errors, hasLength(3));

    await File('${folder.path}${Platform.pathSeparator}BGInfo64.exe')
        .writeAsString('');
    await File('${folder.path}${Platform.pathSeparator}profile.bgi')
        .writeAsString('');
    await File('${folder.path}${Platform.pathSeparator}background.png')
        .writeAsString('');
    expect((await validateBgInfoFolder(folder)).isValid, isTrue);

    await File('${folder.path}${Platform.pathSeparator}second.bgi')
        .writeAsString('');
    final duplicate = await validateBgInfoFolder(folder);
    expect(duplicate.isValid, isFalse);
    expect(duplicate.errors.single, contains('Keep only one .bgi file'));
  });

  test('validates target files as one hostname per line', () {
    final valid = validateTargetFileContents(
      'PC-001\n# Maintenance group\nlocalhost\nPC-001\n',
    );
    expect(valid.isValid, isTrue);
    expect(valid.targets, ['PC-001', 'localhost']);

    final invalid = validateTargetFileContents('PC-001,PC-002\nbad target');
    expect(invalid.isValid, isFalse);
    expect(invalid.errors.first, contains('each hostname on its own line'));
    expect(invalid.errors.last, contains('whitespace'));
  });

  testWidgets('selects and persists a valid target file', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final targetFilePath =
        '${Directory.current.path}${Platform.pathSeparator}classrooms.list';
    final settings = MemorySettingsStore();

    await tester.pumpWidget(
      testApp(
        targetFilePicker: (_) async => targetFilePath,
        targetFileLoader: (_) async => 'PC-001\nPC-002\n',
        settingsStore: settings,
      ),
    );
    await tester.pump();
    await tester.tap(find.byKey(const Key('chooseTargetsFileButton')));
    await tester.runAsync(
      () => Future<void>.delayed(const Duration(milliseconds: 50)),
    );
    await tester.pump();
    await tester.pump(const Duration(milliseconds: 300));

    expect(find.text(File(targetFilePath).absolute.path), findsOneWidget);
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('targetsFileEditor')))
          .controller
          ?.text,
      'PC-001\nPC-002\n',
    );
    expect(settings.value?['targets_file'], File(targetFilePath).absolute.path);
    expect(settings.value?['target_source'], 'file');
  });

  testWidgets('rejects an invalid selected target file with guidance', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final targetFilePath =
        '${Directory.current.path}${Platform.pathSeparator}bad.csv';

    await tester.pumpWidget(
      testApp(
        targetFilePicker: (_) async => targetFilePath,
        targetFileLoader: (_) async => 'PC-001,PC-002',
      ),
    );
    await tester.pump();
    await tester.tap(find.byKey(const Key('chooseTargetsFileButton')));
    await tester.runAsync(
      () => Future<void>.delayed(const Duration(milliseconds: 50)),
    );
    await tester.pump();

    expect(find.text('Target file needs attention'), findsOneWidget);
    expect(
      find.textContaining('each hostname on its own line'),
      findsOneWidget,
    );
    expect(find.text(File(targetFilePath).absolute.path), findsOneWidget);
    expect(find.text(targetFileHelp), findsOneWidget);
  });

  testWidgets('restores and updates persisted settings', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final settings = MemorySettingsStore({
      'dark_mode': false,
      'project_root': r'C:\CTS',
      'target_source': 'direct',
      'targets_file': r'C:\Lists\rooms.txt',
      'direct_targets': 'PC-SAVED',
      'audio_recall': true,
      'display_recall': true,
      'bginfo_install': false,
      'desktop_shortcuts': true,
      'bginfo_folder': 'SavedAssets',
      'backup_folder': r'D:\CTS Backups',
      'deployment_history_folder': r'\\fileserver\CTS\history',
      'max_workers': 4,
      'log_retention_unit': 'months',
      'log_retention_amount': 6,
    });

    await tester.pumpWidget(testApp(settingsStore: settings));
    await tester.pumpAndSettle();
    expect(
      Theme.of(tester.element(find.byType(Scaffold))).brightness,
      Brightness.light,
    );
    expect(find.text('PC-SAVED'), findsOneWidget);

    await tester.enterText(
      find.byKey(const Key('directTargetsField')),
      'PC-UPDATED',
    );
    await tester.tap(find.byKey(const Key('audioRecallSwitch')));
    await tester.pump(const Duration(milliseconds: 300));
    expect(settings.value?['direct_targets'], 'PC-UPDATED');
    expect(settings.value?['audio_recall'], isFalse);
    expect(settings.value?['targets_file'], r'C:\Lists\rooms.txt');

    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('workersField')))
          .controller
          ?.text,
      '4',
    );
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('bgInfoFolderField')))
          .controller
          ?.text,
      'SavedAssets',
    );
    expect(
      tester
          .widget<DropdownButtonFormField<LogRetentionSetting>>(
            find.byKey(const Key('logRetentionUnitField')),
          )
          .initialValue,
      LogRetentionSetting.months,
    );
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('logRetentionAmountField')))
          .controller
          ?.text,
      '6',
    );
    expect(
      tester
          .widget<TextField>(find.byKey(const Key('backupFolderField')))
          .controller
          ?.text,
      r'D:\CTS Backups',
    );
    expect(
      tester
          .widget<TextField>(
            find.byKey(const Key('deploymentHistoryFolderField')),
          )
          .controller
          ?.text,
      r'\\fileserver\CTS\history',
    );
  });

  test('writes settings to disk as JSON', () async {
    final folder = await Directory.systemTemp.createTemp('settings-store-');
    addTearDown(() => folder.delete(recursive: true));
    final store = JsonSettingsStore(
      File('${folder.path}${Platform.pathSeparator}settings.json'),
    );
    final expected = <String, dynamic>{
      'dark_mode': false,
      'max_workers': 7,
      'targets_file': r'C:\Lists\targets.txt',
    };

    await store.save(expected);

    expect(await store.load(), expected);
    expect(store.file.existsSync(), isTrue);
  });

  testWidgets('shows monitoring in the unified operations view', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();

    expect(find.text('Operations'), findsOneWidget);
    expect(find.text('Last action: Ready', findRichText: true), findsOneWidget);
    expect(find.text('Scan results'), findsOneWidget);
    expect(
      find.text('Select the targets above, then choose Scan to inspect them.'),
      findsOneWidget,
    );
    expect(find.byKey(const Key('startMonitoringButton')), findsOneWidget);
  });

  testWidgets('exposes primary actions to assistive technologies', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final semanticsHandle = tester.ensureSemantics();

    await tester.pumpWidget(testApp());
    await tester.pump();

    final monitor = tester.getSemantics(
      find.byKey(const Key('startMonitoringButton')),
    );
    final deploy = tester.getSemantics(find.byKey(const Key('deployButton')));
    final uninstall = tester.getSemantics(
      find.byKey(const Key('uninstallButton')),
    );
    final settings = tester.getSemantics(
      find.byKey(const Key('settingsButton')),
    );
    expect(monitor.label, contains('Scan'));
    expect(monitor.getSemanticsData().hasAction(SemanticsAction.tap), isTrue);
    expect(deploy.label, contains('Deploy'));
    expect(deploy.getSemanticsData().hasAction(SemanticsAction.tap), isTrue);
    expect(uninstall.label, contains('Uninstall'));
    expect(uninstall.getSemanticsData().hasAction(SemanticsAction.tap), isTrue);
    expect(settings.label, contains('Settings'));
    expect(settings.getSemanticsData().hasAction(SemanticsAction.tap), isTrue);
    semanticsHandle.dispose();
  });

  testWidgets('warns before uninstalling selected PCs', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();
    // Font metrics differ between machines, so the button may sit below the fold.
    await tester.ensureVisible(find.byKey(const Key('uninstallButton')));
    await tester.pumpAndSettle();
    await tester.tap(find.byKey(const Key('uninstallButton')));
    await tester.pumpAndSettle();

    expect(find.text('Uninstall from selected PCs?'), findsOneWidget);
    expect(find.byKey(const Key('confirmUninstallButton')), findsOneWidget);
    expect(find.text('Cancel'), findsOneWidget);
  });

  testWidgets('keeps non-success messages in a dismissible dialog', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'target_source': TargetSource.direct.name,
          'direct_targets': '',
        }),
      ),
    );
    await tester.pumpAndSettle();
    await tester.ensureVisible(find.byKey(const Key('deployButton')));
    await tester.pumpAndSettle();
    await tester.tap(find.byKey(const Key('deployButton')));
    await tester.pumpAndSettle();

    expect(find.text('Action needed'), findsOneWidget);
    expect(find.text('Enter at least one target PC.'), findsOneWidget);
    expect(
      find.byKey(const Key('persistentMessageCloseButton')),
      findsOneWidget,
    );
    expect(find.byType(SnackBar), findsNothing);
  });

  testWidgets('remains usable at 200 percent text scaling', (tester) async {
    tester.view.physicalSize = const Size(1400, 1100);
    tester.view.devicePixelRatio = 1;
    tester.platformDispatcher.textScaleFactorTestValue = 2;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    addTearDown(tester.platformDispatcher.clearTextScaleFactorTestValue);

    await tester.pumpWidget(testApp());
    await tester.pump();

    expect(tester.takeException(), isNull);
    expect(find.byKey(const Key('startMonitoringButton')), findsOneWidget);
    expect(find.byKey(const Key('deployButton')), findsOneWidget);
  });

  testWidgets('toggles between light and dark themes', (tester) async {
    await tester.pumpWidget(testApp());
    await tester.pump();

    expect(
      Theme.of(tester.element(find.byType(Scaffold))).brightness,
      Brightness.dark,
    );
    await tester.tap(find.byKey(const Key('themeToggleButton')));
    await tester.pumpAndSettle();
    expect(
      Theme.of(tester.element(find.byType(Scaffold))).brightness,
      Brightness.light,
    );
  });

  testWidgets('previews targets.txt with reload and save controls', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pumpAndSettle();

    expect(find.byKey(const Key('targetsFileEditor')), findsOneWidget);
    expect(find.byKey(const Key('reloadTargetsButton')), findsOneWidget);
    expect(find.byKey(const Key('saveTargetsButton')), findsOneWidget);
  });

  testWidgets('allows targets to be entered without targets.txt', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(testApp());
    await tester.pump();
    await tester.tap(find.text('Enter directly'));
    await tester.pump();

    final targetField = find.byKey(const Key('directTargetsField'));
    expect(targetField, findsOneWidget);
    await tester.enterText(targetField, 'PC-001\nPC-002');
    expect(find.text('PC-001\nPC-002'), findsOneWidget);
  });

  testWidgets('previews an AD OU and copies it to the targets file', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final store = MemorySettingsStore({
      'target_source': 'activeDirectory',
      'ad_target_query': {
        'search_base': 'OU=Rooms,DC=example,DC=edu',
        'include_sub_ous': true,
        'skip_disabled': true,
        'name_filter': '',
      },
    });
    final executor = FakeDirectoryExecutor();

    await tester.pumpWidget(
      testApp(settingsStore: store, directoryExecutor: executor),
    );
    await tester.pumpAndSettle();

    expect(find.text('OU=Rooms,DC=example,DC=edu'), findsOneWidget);
    await tester.tap(find.byKey(const Key('adIncludeSubOusSwitch')));
    await tester.enterText(
      find.byKey(const Key('adNameFilterField')),
      'RM101-*',
    );
    await tester.pump();
    await tester.ensureVisible(
      find.byKey(const Key('previewDirectoryTargetsButton')),
    );
    await tester.tap(find.byKey(const Key('previewDirectoryTargetsButton')));
    await tester.pumpAndSettle();

    final call = executor.calls.single;
    expect(call.join(' '), contains('QueryActiveDirectory.ps1'));
    expect(
      call,
      containsAllInOrder([
        '-SearchBase',
        'OU=Rooms,DC=example,DC=edu',
        '-NameFilter',
        'RM101-*',
      ]),
    );
    expect(call, isNot(contains('-Recurse')));
    expect(find.text('Preview: 2 PCs, 1 disabled skipped'), findsOneWidget);
    expect(find.text('RM101-01\nRM101-02'), findsOneWidget);

    await tester.tap(find.byKey(const Key('copyDirectoryTargetsButton')));
    await tester.pumpAndSettle();
    final editor = tester.widget<TextField>(
      find.byKey(const Key('targetsFileEditor')),
    );
    expect(editor.controller?.text, contains('RM101-01\nRM101-02'));

    await tester.pump(const Duration(seconds: 2));
    final saved = store.value!;
    expect(saved['target_source'], 'file');
    expect((saved['ad_target_query'] as Map)['include_sub_ous'], isFalse);
    expect((saved['ad_target_query'] as Map)['name_filter'], 'RM101-*');
  });

  testWidgets('shows the AD query error in the preview', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeDirectoryExecutor(
      computers: {'ok': false, 'error': 'There is no such object.'},
    );

    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'target_source': 'activeDirectory',
          'ad_target_query': {'search_base': 'OU=Gone,DC=example,DC=edu'},
        }),
        directoryExecutor: executor,
      ),
    );
    await tester.pumpAndSettle();
    await tester.ensureVisible(
      find.byKey(const Key('previewDirectoryTargetsButton')),
    );
    await tester.tap(find.byKey(const Key('previewDirectoryTargetsButton')));
    await tester.pumpAndSettle();

    expect(find.text('Error: There is no such object.'), findsOneWidget);
    final copy = tester.widget<OutlinedButton>(
      find.byKey(const Key('copyDirectoryTargetsButton')),
    );
    expect(copy.onPressed, isNull);
  });

  testWidgets('browses AD OUs and uses the chosen one', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeDirectoryExecutor();

    await tester.pumpWidget(testApp(directoryExecutor: executor));
    await tester.pumpAndSettle();
    await tester.tap(find.text('AD OU'));
    await tester.pumpAndSettle();
    expect(find.text('No OU chosen'), findsOneWidget);

    await tester.tap(find.byKey(const Key('browseAdOuButton')));
    await tester.pumpAndSettle();
    expect(find.text('Choose an Active Directory OU'), findsOneWidget);
    expect(find.text('Rooms'), findsOneWidget);

    await tester.tap(
      find.byKey(const Key('ouChild-OU=Rooms,DC=example,DC=edu')),
    );
    await tester.pumpAndSettle();
    expect(
      executor.calls.last,
      containsAllInOrder(['-SearchBase', 'OU=Rooms,DC=example,DC=edu']),
    );

    await tester.tap(find.byKey(const Key('ouUseButton')));
    await tester.pumpAndSettle();
    expect(find.text('OU=Rooms,DC=example,DC=edu'), findsOneWidget);
  });

  testWidgets('hides the Entra ID source until it is enabled', (tester) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final store = MemorySettingsStore({'target_source': 'entraId'});

    await tester.pumpWidget(testApp(settingsStore: store));
    await tester.pumpAndSettle();
    expect(find.text('Entra ID (Beta)'), findsNothing);
    expect(find.byKey(const Key('targetsFileEditor')), findsOneWidget);

    await tester.tap(find.byKey(const Key('settingsButton')));
    await tester.pumpAndSettle();
    await tester.ensureVisible(find.byKey(const Key('entraIdEnabledSwitch')));
    await tester.tap(find.byKey(const Key('entraIdEnabledSwitch')));
    await tester.pumpAndSettle();
    await tester.tap(find.text('Done'));
    await tester.pumpAndSettle();

    expect(find.text('Entra ID (Beta)'), findsOneWidget);
    await tester.tap(find.text('Entra ID (Beta)'));
    await tester.pumpAndSettle();
    expect(find.text('No group chosen'), findsOneWidget);

    await tester.pump(const Duration(seconds: 2));
    expect(store.value!['entra_id_enabled'], isTrue);
    expect(store.value!['target_source'], 'entraId');
  });

  testWidgets('directory target sources fit at 200% text', (tester) async {
    tester.view.physicalSize = const Size(1400, 1100);
    tester.view.devicePixelRatio = 1;
    tester.platformDispatcher.textScaleFactorTestValue = 2;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    addTearDown(tester.platformDispatcher.clearTextScaleFactorTestValue);
    final executor = FakeDirectoryExecutor();

    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'target_source': 'activeDirectory',
          'entra_id_enabled': true,
          'ad_target_query': {'search_base': 'OU=Rooms,DC=example,DC=edu'},
        }),
        directoryExecutor: executor,
      ),
    );
    await tester.pumpAndSettle();
    expect(tester.takeException(), isNull);
    expect(find.byKey(const Key('adNameFilterField')), findsOneWidget);

    await tester.ensureVisible(find.byKey(const Key('browseAdOuButton')));
    await tester.tap(find.byKey(const Key('browseAdOuButton')));
    await tester.pumpAndSettle();
    expect(tester.takeException(), isNull);
    expect(find.byKey(const Key('ouUseButton')), findsOneWidget);
    await tester.tap(find.text('Cancel'));
    await tester.pumpAndSettle();

    await tester.ensureVisible(find.text('Entra ID (Beta)'));
    await tester.tap(find.text('Entra ID (Beta)'));
    await tester.pumpAndSettle();
    await tester.ensureVisible(find.byKey(const Key('chooseEntraGroupButton')));
    await tester.tap(find.byKey(const Key('chooseEntraGroupButton')));
    await tester.pumpAndSettle();
    expect(tester.takeException(), isNull);
    expect(find.byKey(const Key('entraGroupSearch')), findsOneWidget);
  });

  test('colors severity words and makes fatal bold', () {
    final spans = buildSeveritySpans(
      'DEBUG details INFO ok WARNING careful ERROR failed FATAL stopped',
    );
    final debug = spans.firstWhere((span) => span.text == 'DEBUG');
    final info = spans.firstWhere((span) => span.text == 'INFO');
    final warning = spans.firstWhere((span) => span.text == 'WARNING');
    final error = spans.firstWhere((span) => span.text == 'ERROR');
    final fatal = spans.firstWhere((span) => span.text == 'FATAL');

    expect(debug.style?.color, const Color(0xff94a3b8));
    expect(info.style?.color, const Color(0xff22c55e));
    expect(warning.style?.color, const Color(0xffff9800));
    expect(error.style?.color, const Color(0xffef4444));
    expect(fatal.style?.color, const Color(0xffef4444));
    expect(fatal.style?.fontWeight, FontWeight.bold);
  });

  test('filters detailed logs by PC and finds matching PC choices', () {
    const log = '''2026 INFO PC-001: Install complete
2026 ERROR PC-002: Display driver failed
2026 WARNING PC-001: Restart recommended''';

    expect(
      filterDetailedLog(log, selectedPc: 'PC-001'),
      '''2026 INFO PC-001: Install complete
2026 WARNING PC-001: Restart recommended''',
    );
    expect(filterPcChoices(['PC-001', 'PC-002', 'LAB-003'], 'pc-002'), [
      'PC-002',
    ]);
  });

  test('fills in non-deployed script statuses', () {
    final statuses = completeScriptStatusList(const [
      ScriptDeploymentResult(
        name: r'installer_scripts\Cleanup.ps1',
        severity: 'info',
        messages: [],
      ),
    ]);

    expect(statuses, hasLength(allDeploymentScriptNames.length));
    expect(
      statuses
          .firstWhere((script) => scriptFileName(script.name) == 'Cleanup.ps1')
          .severity,
      'info',
    );
    expect(
      statuses
          .firstWhere(
            (script) => script.name == 'InstallAudioDeviceCmdlets.ps1',
          )
          .severity,
      'not_deployed',
    );
  });

  test('truncates displayed computer names to fifteen characters', () {
    expect(truncateComputerName('PC-123'), 'PC-123');
    expect(
      truncateComputerName('COMPUTER-NAME-THAT-IS-LONG'),
      'COMPUTER-NAM...',
    );
    expect(truncateComputerName('COMPUTER-NAM...'), hasLength(15));
  });

  test('parses grouped per-PC deployment results', () {
    final report = DeploymentReport.fromJson({
      'log_file': r'C:\logs\deployment.log',
      'pcs': [
        {
          'pc': 'PC-001',
          'highest_severity': 'warning',
          'issues': <Map<String, String>>[],
          'scripts': [
            {
              'name': r'installer_scripts\Cleanup.ps1',
              'severity': 'warning',
              'messages': ['Restart recommended'],
            },
          ],
        },
      ],
    });

    expect(report.logFile, r'C:\logs\deployment.log');
    expect(report.pcs.single.pc, 'PC-001');
    expect(report.pcs.single.hasProblems, isTrue);
    expect(report.pcs.single.scripts.single.severity, 'warning');
    expect(report.pcs.single.scripts.single.messages, ['Restart recommended']);
  });

  test('parses monitoring results and BGInfo startup method', () {
    final report = MonitoringReport.fromJson({
      'log_file': r'C:\logs\monitor.log',
      'pcs': [
        {
          'pc': 'PC-001',
          'online': true,
          'winrm': true,
          'scanned_at': '2026-09-18T16:29:00.000Z',
          'cts_deployed': true,
          'audio_configured': false,
          'display_configured': true,
          'logout_shortcut': true,
          'reboot_shortcut': true,
          'bginfo_deployed': true,
          'bginfo_executable': true,
          'bginfo_profile': true,
          'bginfo_background': true,
          'bginfo_startup': true,
          'bginfo_startup_method': 'av_config_recall.bat',
          'audio_device_cmdlets_versions': ['3.2', '3.3'],
          'display_config_versions': ['6.0.1'],
          'audio_configuration': {
            'levels': {
              'PlaybackVolume': '55%',
              'PlaybackCommunicationVolume': '55%',
              'RecordingVolume': '81%',
              'RecordingCommunicationVolume': '81%',
            },
            'devices': [
              {
                'Name': 'Headphones',
                'Type': 'Playback',
                'Default': true,
                'DefaultCommunication': true,
              },
              {
                'Name': 'AVerMedia ExtremeCap UAC',
                'Type': 'Recording',
                'Default': true,
                'DefaultCommunication': true,
              },
            ],
          },
          'display_configuration': {
            'mode': 'Extended desktop',
            'profile_path': r'C:\ProgramData\CTS\display_config_profile.xml',
            'monitors': [
              {
                'number': 1,
                'name': 'DELL P2314T',
                'width': 1920,
                'height': 1080,
                'x': 0,
                'y': 0,
                'rotation': 0,
                'refresh_rate': 60,
                'primary': true,
              },
            ],
          },
          'deployment_intent': {
            'recorded_at': '2026-09-14T10:00:00-07:00',
            'audio_recall': false,
            'display_recall': true,
            'bginfo_install': false,
            'desktop_shortcuts': false,
          },
        },
      ],
    });

    expect(report.pcs.single.bgInfoStartupMethod, 'av_config_recall.bat');
    expect(report.pcs.single.audioConfigured, isFalse);
    expect(report.pcs.single.audioDeviceCmdletsVersions, ['3.2', '3.3']);
    expect(report.pcs.single.scannedAt, '2026-09-18T16:29:00.000Z');
    expect(
      report.pcs.single.audioConfiguration?.devices.first['Name'],
      'Headphones',
    );
    expect(monitoringDeviceNames(report.pcs.single), [
      'Headphones (Playback)',
      'AVerMedia ExtremeCap UAC (Recording)',
      'DELL P2314T (Display)',
    ]);
    expect(
      matchesMonitoringDeviceSearch(report.pcs.single, 'playback'),
      isTrue,
    );
    expect(matchesMonitoringDeviceSearch(report.pcs.single, 'p2314'), isTrue);
    expect(
      matchesMonitoringDeviceSearch(report.pcs.single, 'headphones avermedia'),
      isTrue,
    );
    expect(
      matchesMonitoringDeviceSearch(
        report.pcs.single,
        'headphones; extremeCap, display',
      ),
      isTrue,
    );
    expect(
      matchesMonitoringDeviceSearch(report.pcs.single, 'projector'),
      isFalse,
    );
    expect(isHealthyMonitoringResult(report.pcs.single), isTrue);
    expect(report.pcs.single.displayConfiguration?.mode, 'Extended desktop');
    expect(
      report.pcs.single.displayConfiguration?.monitors.single.resolution,
      '1920 × 1080',
    );
    expect(report.pcs.single.deploymentIntent?.audioRecall, isFalse);
    expect(report.pcs.single.deploymentIntent?.displayRecall, isTrue);
    expect(report.pcs.single.isUninstalled, isFalse);
    expect(missingConfigurationFilesForRestore(report.pcs.single), isEmpty);
  });

  test('keeps monitored audio devices individually searchable', () {
    final result = MonitoringReport.fromJson({
      'pcs': [
        {
          'pc': 'PC-CAM313',
          'audio_configuration': {
            'levels': {
              'PlaybackVolume': '55%',
              'PlaybackCommunicationVolume': '55%',
              'RecordingVolume': '81%',
              'RecordingCommunicationVolume': '81%',
            },
            'devices': [
              {
                'Name': 'ExtronScalerD (Intel(R) Display Audio)',
                'Type': 'Playback',
                'Default': true,
                'DefaultCommunication': true,
              },
              {
                'Name': 'Speakers (Realtek(R) Audio)',
                'Type': 'Playback',
                'Default': false,
                'DefaultCommunication': false,
              },
              {
                'Name': 'Microphone (Live Streamer CAM313 Microphone)',
                'Type': 'Recording',
                'Default': true,
                'DefaultCommunication': false,
              },
              {
                'Name': 'Microphone (USB Audio Device)',
                'Type': 'Recording',
                'Default': false,
                'DefaultCommunication': true,
              },
            ],
          },
        },
      ],
    }).pcs.single;

    expect(monitoringDeviceNames(result), [
      'ExtronScalerD (Intel(R) Display Audio) (Playback)',
      'Microphone (Live Streamer CAM313 Microphone) (Recording)',
      'Microphone (USB Audio Device) (Recording)',
    ]);
    expect(matchesMonitoringDeviceSearch(result, 'CAM313'), isTrue);
    expect(matchesMonitoringDeviceSearch(result, 'Realtek'), isFalse);
    expect(matchesMonitoringDeviceSearch(result, 'projector'), isFalse);
  });

  test(
    'uses deployment intent when identifying restorable missing configs',
    () {
      final result = MonitoringReport.fromJson({
        'pcs': [
          {
            'pc': 'PC-RESTORE',
            'online': true,
            'winrm': true,
            'cts_deployed': true,
            'audio_configured': false,
            'display_configured': false,
            'deployment_intent': {
              'audio_recall': true,
              'display_recall': false,
            },
          },
        ],
      }).pcs.single;

      expect(
        missingConfigurationFilesForRestore(result),
        unorderedEquals(audioConfigurationFileNames),
      );
    },
  );

  test('recognizes an uninstall record when CTS is absent', () {
    final report = MonitoringReport.fromJson({
      'pcs': [
        {
          'pc': 'PC-REMOVED',
          'online': true,
          'winrm': true,
          'cts_deployed': false,
          'uninstall_recorded_at': '2026-09-17T12:00:00-07:00',
        },
      ],
    });

    expect(report.pcs.single.isUninstalled, isTrue);
  });

  testWidgets('asks for a folder before enabling Wallpaper Overlay', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(
      testApp(
        directoryPicker: (initial) async => '$initial\\Fall',
        wallpaperOverlayValidator: (_) async =>
            const WallpaperOverlayFolderValidation([]),
      ),
    );
    await tester.pump();

    await tester.ensureVisible(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.tap(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.pumpAndSettle();
    expect(find.text(wallpaperOverlayFolderHelp), findsOneWidget);
    expect(
      find.byKey(const Key('wallpaperOverlayModalDesignerButton')),
      findsOneWidget,
    );

    await tester.tap(
      find.byKey(const Key('wallpaperOverlayModalSelectButton')),
    );
    await tester.pumpAndSettle();
    expect(
      tester
          .widget<SwitchListTile>(
            find.byKey(const Key('wallpaperOverlaySwitch')),
          )
          .value,
      isTrue,
    );
  });

  testWidgets('keeps an invalid Wallpaper Overlay folder disabled', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);

    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'wallpaper_overlay_folder': r'C:\Profiles\Broken',
        }),
        wallpaperOverlayValidator: (_) async =>
            const WallpaperOverlayFolderValidation([
              'Add wallpaper_overlay.json to the folder.',
            ]),
      ),
    );
    await tester.pump();

    await tester.ensureVisible(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.tap(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.pumpAndSettle();

    expect(
      find.text('Wallpaper overlay folder needs attention'),
      findsOneWidget,
    );
    expect(
      find.text('• Add wallpaper_overlay.json to the folder.'),
      findsOneWidget,
    );
    await tester.tap(find.byKey(const Key('wallpaperOverlayErrorCloseButton')));
    await tester.pumpAndSettle();
    expect(
      tester
          .widget<SwitchListTile>(
            find.byKey(const Key('wallpaperOverlaySwitch')),
          )
          .value,
      isFalse,
    );
  });

  testWidgets('BGInfo and Wallpaper Overlay are mutually exclusive', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1200, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final store = MemorySettingsStore({
      'bginfo_install': true,
      'bginfo_folder': r'C:\BGInfo\Old',
      'wallpaper_overlay_folder': r'C:\Profiles\Fall',
    });

    await tester.pumpWidget(
      testApp(
        settingsStore: store,
        bgInfoAssetValidator: (_) async => const BgInfoFolderValidation.valid(),
        wallpaperOverlayValidator: (_) async =>
            const WallpaperOverlayFolderValidation([]),
      ),
    );
    await tester.pumpAndSettle();

    bool switchValue(String key) =>
        tester.widget<SwitchListTile>(find.byKey(Key(key))).value;
    expect(switchValue('bgInfoSwitch'), isTrue);

    await tester.ensureVisible(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.tap(find.byKey(const Key('wallpaperOverlaySwitch')));
    await tester.pumpAndSettle();
    expect(switchValue('wallpaperOverlaySwitch'), isTrue);
    expect(switchValue('bgInfoSwitch'), isFalse);
    expect(
      find.textContaining('BGInfo was turned off because Wallpaper Overlay'),
      findsOneWidget,
    );
    await tester.tap(find.byKey(const Key('persistentMessageCloseButton')));
    await tester.pumpAndSettle();

    await tester.ensureVisible(find.byKey(const Key('bgInfoSwitch')));
    await tester.tap(find.byKey(const Key('bgInfoSwitch')));
    await tester.pumpAndSettle();
    expect(switchValue('bgInfoSwitch'), isTrue);
    expect(switchValue('wallpaperOverlaySwitch'), isFalse);

    await tester.pump(const Duration(seconds: 2));
    expect(store.value?['bginfo_install'], isTrue);
    expect(store.value?['wallpaper_overlay_install'], isFalse);
    expect(store.value?['wallpaper_overlay_folder'], r'C:\Profiles\Fall');
  });

  testWidgets('prefers Wallpaper Overlay when settings enable both', (
    tester,
  ) async {
    await tester.pumpWidget(
      testApp(
        settingsStore: MemorySettingsStore({
          'bginfo_install': true,
          'bginfo_folder': r'C:\BGInfo\Old',
          'wallpaper_overlay_install': true,
          'wallpaper_overlay_folder': r'C:\Profiles\Fall',
        }),
        bgInfoAssetValidator: (_) async => const BgInfoFolderValidation.valid(),
        wallpaperOverlayValidator: (_) async =>
            const WallpaperOverlayFolderValidation([]),
      ),
    );
    await tester.pumpAndSettle();

    bool switchValue(String key) =>
        tester.widget<SwitchListTile>(find.byKey(Key(key))).value;
    expect(switchValue('wallpaperOverlaySwitch'), isTrue);
    expect(switchValue('bgInfoSwitch'), isFalse);
  });

  testWidgets('wallpaper designer previews with the renderer at 200% text', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    tester.platformDispatcher.textScaleFactorTestValue = 2;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    addTearDown(tester.platformDispatcher.clearTextScaleFactorTestValue);
    final executor = FakeRendererExecutor();
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));

    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    // The preview runs real file I/O, so give it real time until it settles.
    String previewStatus() => tester
        .widget<Text>(find.byKey(const Key('designerPreviewStatus')))
        .data!;
    for (var i = 0; i < 100; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 700));
      if (previewStatus() == 'Preview updated.') break;
    }

    expect(tester.takeException(), isNull);
    expect(previewStatus(), 'Preview updated.');
    expect(find.byKey(const Key('designerPreviewImage')), findsOneWidget);
    expect(
      executor.calls.any((call) => call.contains('-Command')),
      isTrue,
      reason: 'checks the execution policy before rendering',
    );
    final previewCall = executor.calls.firstWhere(
      (call) => call.contains('-PreviewOutput'),
    );
    expect(previewCall, contains('-AssetDirectory'));

    // Editing a line marks the layout unsaved; an unknown field pauses preview.
    await tester.ensureVisible(find.byKey(const Key('designerBlockText-0')));
    await tester.pump();
    await tester.enterText(
      find.byKey(const Key('designerBlockText-0')),
      'Hello {Nobody}',
    );
    await tester.pump();
    expect(find.textContaining('Wallpaper designer (unsaved)'), findsOneWidget);
    await tester.pump(const Duration(milliseconds: 700));
    expect(find.textContaining('Preview paused'), findsOneWidget);
    await tester.ensureVisible(find.byKey(const Key('designerProblems')));
    await tester.pump();
    expect(find.textContaining('uses {Nobody}'), findsOneWidget);
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer eyedropper reads a color from the preview', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor();
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));

    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    String previewStatus() => tester
        .widget<Text>(find.byKey(const Key('designerPreviewStatus')))
        .data!;
    for (var i = 0; i < 100; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 700));
      if (previewStatus() == 'Preview updated.') break;
    }
    expect(previewStatus(), 'Preview updated.');

    expect(find.byKey(const Key('designerEyedropperLayer')), findsNothing);
    await tester.tap(find.byKey(const Key('designerEyedropperToggle')));
    await tester.pump();
    expect(find.byKey(const Key('designerEyedropperLayer')), findsOneWidget);

    // Esc cancels without picking.
    await tester.sendKeyEvent(LogicalKeyboardKey.escape);
    await tester.pump();
    expect(find.byKey(const Key('designerEyedropperLayer')), findsNothing);

    await tester.tap(find.byKey(const Key('designerEyedropperToggle')));
    await tester.pump();
    await tester.tap(find.byKey(const Key('designerEyedropperLayer')));
    // Decoding the image runs on the engine, outside the fake clock.
    for (var i = 0; i < 50; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump();
      if (find.byKey(const Key('designerPickedColor')).evaluate().isNotEmpty) {
        break;
      }
    }

    // The test preview is one transparent pixel, which reads as black.
    expect(find.byKey(const Key('designerPickedColor')), findsOneWidget);
    expect(
      tester
          .widget<SelectableText>(
            find.byKey(const Key('designerPickedColorText')),
          )
          .data,
      '#000000   ·   RGB 0, 0, 0',
    );
    expect(find.byKey(const Key('designerEyedropperLayer')), findsNothing);
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer moves and resizes blocks in the preview', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    // Boxes that match the starter layout at 1920 x 1080: a centered block
    // 8% above the middle, and a bottom-right block 2.5% / 6% from the edges.
    final executor = FakeRendererExecutor(
      layoutJson:
          '{"width":1920,"height":1080,"blocks":['
          '{"left":760,"top":378.6,"width":400,"height":150},'
          '{"left":1600,"top":850,"width":272,"height":165.2}]}',
    );
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-drag-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));

    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    for (var i = 0; i < 100; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 700));
      if (find
          .byKey(const Key('designerPreviewBlock-1'))
          .evaluate()
          .isNotEmpty) {
        break;
      }
    }
    expect(find.byKey(const Key('designerPreviewBlock-0')), findsOneWidget);
    expect(find.byKey(const Key('designerPreviewBlock-1')), findsOneWidget);

    String field(String label, int index) => tester
        .widget<TextField>(find.widgetWithText(TextField, label).at(index))
        .controller!
        .text;

    // Selecting a block shows resize handles and highlights its card.
    await tester.tap(find.byKey(const Key('designerPreviewBlock-0')));
    await tester.pump();
    expect(find.text('Text block 1 (selected)'), findsOneWidget);
    expect(find.byKey(const Key('designerResizeHandleBottomRight')), findsOne);

    // + resizes by 5% around the anchor, so a centered block stays centered.
    await tester.sendKeyEvent(LogicalKeyboardKey.equal);
    await tester.pump();
    // Line sizes show in each line's style summary.
    expect(find.textContaining(' · 3.15% · '), findsOneWidget);
    expect(find.textContaining(' · 9.45% · '), findsOneWidget);
    expect(field('Offset X %', 0), '0');
    expect(field('Offset Y %', 0), '-8');
    expect(find.byKey(const Key('blockAnchor-0-center')), findsOneWidget);

    // Arrow keys nudge by 0.1% (1% with Shift). Moving the block makes it
    // Custom: its offsets become the top-center point (it is center aligned)
    // measured from the screen's top-left corner. The box is now 420 x 157.5
    // at (750, 374.85).
    await tester.sendKeyEvent(LogicalKeyboardKey.arrowLeft);
    await tester.pump();
    expect(find.byKey(const Key('blockAnchor-0-custom')), findsOneWidget);
    expect(field('Offset X %', 0), '49.9');
    expect(field('Offset Y %', 0), '34.71');
    expect(find.byKey(const Key('blockResetOffsets-0')), findsNothing);
    await tester.sendKeyDownEvent(LogicalKeyboardKey.shiftLeft);
    await tester.sendKeyEvent(LogicalKeyboardKey.arrowDown);
    await tester.sendKeyUpEvent(LogicalKeyboardKey.shiftLeft);
    await tester.pump();
    expect(field('Offset Y %', 0), '35.71');

    // Dragging a corner scales every line in the block together.
    await tester.drag(
      find.byKey(const Key('designerResizeHandleBottomRight')),
      const Offset(80, 40),
    );
    await tester.pump();
    double lineSize(int line) {
      final summary = tester
          .widget<Text>(
            find.descendant(
              of: find.byKey(Key('designerLineStyle-0-$line')),
              matching: find.textContaining('% · '),
            ),
          )
          .data!;
      return double.parse(RegExp(r' · ([\d.]+)% · ').firstMatch(summary)![1]!);
    }

    final first = lineSize(0);
    final second = lineSize(1);
    expect(first, greaterThan(3.15));
    expect(second / first, closeTo(3, 0.05));

    // Dragging the bottom-right block makes it Custom too. It is right
    // aligned, so its offsets are its top-right corner.
    final scale =
        tester.getSize(find.byKey(const Key('designerPreviewImage'))).width /
        1920;
    final gesture = await tester.startGesture(
      tester.getCenter(find.byKey(const Key('designerPreviewBlock-1'))),
    );
    // Movement counts from the press, including the drag threshold.
    await gesture.moveBy(const Offset(-40, 0));
    await gesture.moveBy(const Offset(-60, -50));
    await tester.pump();
    // While dragging, the moved pixels follow the pointer.
    expect(find.text('Text block 2 (selected)'), findsOneWidget);
    await gesture.up();
    await tester.pump();
    final offsetX = double.parse(field('Offset X %', 1));
    final offsetY = double.parse(field('Offset Y %', 1));
    expect(
      offsetX,
      closeTo(1872 / 1920 * 100 - 100 / scale / 1920 * 100, 0.05),
    );
    expect(offsetY, closeTo(850 / 1080 * 100 - 50 / scale / 1080 * 100, 0.05));
    expect(find.byKey(const Key('blockAnchor-1-custom')), findsOneWidget);
    expect(find.textContaining('Wallpaper designer (unsaved)'), findsOneWidget);

    // Picking a position again snaps the block back to it.
    final bottomRight = find.byKey(
      const Key('blockAnchorOption-1-bottomRight'),
    );
    await tester.ensureVisible(bottomRight);
    await tester.pump();
    await tester.tap(bottomRight);
    await tester.pump();
    expect(find.byKey(const Key('blockAnchor-1-bottomRight')), findsOneWidget);
    expect(field('Offset X %', 1), '0');
    expect(field('Offset Y %', 1), '0');
    expect(find.byKey(const Key('blockResetOffsets-1')), findsOneWidget);
    // Let the double-click timer from the first tap run out.
    await tester.pump(const Duration(milliseconds: 500));
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer fits a narrow window at 200% text', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(900, 900);
    tester.view.devicePixelRatio = 1;
    tester.platformDispatcher.textScaleFactorTestValue = 2;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    addTearDown(tester.platformDispatcher.clearTextScaleFactorTestValue);
    final executor = FakeRendererExecutor(
      layoutJson:
          '{"width":1920,"height":1080,"blocks":['
          '{"left":760,"top":378.6,"width":400,"height":150},'
          '{"left":1600,"top":850,"width":272,"height":165.2}]}',
    );
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-narrow-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));
    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    for (var i = 0; i < 100; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 300));
      if (find
          .byKey(const Key('designerPreviewBlock-1'))
          .evaluate()
          .isNotEmpty) {
        break;
      }
    }
    expect(find.byKey(const Key('designerPreviewImage')), findsOneWidget);
    await tester.tap(find.byKey(const Key('designerPreviewBlock-0')));
    await tester.pump();
    expect(find.byKey(const Key('designerBlockDelete')), findsOneWidget);
    await tester.pump(const Duration(milliseconds: 500));
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer reveals, duplicates, removes and undoes', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor(
      layoutJson:
          '{"width":1920,"height":1080,"blocks":['
          '{"left":760,"top":378.6,"width":400,"height":150},'
          '{"left":1600,"top":850,"width":272,"height":165.2}]}',
    );
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-ux-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));
    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    Future<void> settlePreview() async {
      for (var i = 0; i < 100; i++) {
        await tester.runAsync(
          () => Future<void>.delayed(const Duration(milliseconds: 20)),
        );
        await tester.pump(const Duration(milliseconds: 300));
        if (find
            .byKey(const Key('designerPreviewBlock-1'))
            .evaluate()
            .isNotEmpty) {
          return;
        }
      }
    }

    await settlePreview();
    final editor = tester.getRect(find.byKey(const Key('designerEditor')));

    // Selecting a block in the preview scrolls its card into view.
    expect(
      tester.getTopLeft(find.text('Text block 2')).dy,
      greaterThan(editor.bottom),
      reason: 'the second card starts below the visible editor',
    );
    await tester.tap(find.byKey(const Key('designerPreviewBlock-1')));
    for (var i = 0; i < 4; i++) {
      await tester.pump(const Duration(milliseconds: 150));
    }
    final header = tester.getTopLeft(find.text('Text block 2 (selected)')).dy;
    expect(header, greaterThanOrEqualTo(editor.top));
    expect(header, lessThan(editor.bottom - 100));

    // The block toolbar removes it; Undo and Redo step through the change.
    expect(find.text('Text blocks (2)'), findsOneWidget);
    await tester.tap(find.byKey(const Key('designerBlockDelete')));
    await tester.pump();
    expect(find.text('Text blocks (1)'), findsOneWidget);
    await tester.tap(find.byKey(const Key('designerUndoButton')));
    await tester.pump();
    expect(find.text('Text blocks (2)'), findsOneWidget);
    await tester.tap(find.byKey(const Key('designerRedoButton')));
    await tester.pump();
    expect(find.text('Text blocks (1)'), findsOneWidget);
    await tester.sendKeyDownEvent(LogicalKeyboardKey.controlLeft);
    await tester.sendKeyEvent(LogicalKeyboardKey.keyZ);
    await tester.sendKeyUpEvent(LogicalKeyboardKey.controlLeft);
    await tester.pump();
    expect(find.text('Text blocks (2)'), findsOneWidget);

    // Ctrl+D duplicates the selected block as a Custom block just after it.
    await settlePreview();
    await tester.tap(find.byKey(const Key('designerPreviewBlock-0')));
    await tester.pump();
    await tester.sendKeyDownEvent(LogicalKeyboardKey.controlLeft);
    await tester.sendKeyEvent(LogicalKeyboardKey.keyD);
    await tester.sendKeyUpEvent(LogicalKeyboardKey.controlLeft);
    await tester.pump();
    await tester.pump(const Duration(milliseconds: 400));
    expect(find.text('Text blocks (3)'), findsOneWidget);
    expect(find.text('Text block 2 (selected)'), findsOneWidget);
    expect(find.byKey(const Key('blockAnchor-1-custom')), findsOneWidget);

    // The preview can be drawn at other screen shapes, such as 4:3.
    await tester.tap(find.text('4:3'));
    await tester.pump();
    await tester.pump(const Duration(milliseconds: 300));
    for (var i = 0; i < 20; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 100));
    }
    final sizes = [
      for (final call in executor.calls)
        if (call.contains('-PreviewWidth'))
          '${call[call.indexOf('-PreviewWidth') + 1]}x'
              '${call[call.indexOf('-PreviewHeight') + 1]}',
    ];
    expect(sizes, contains('1440x1080'));
    await tester.pump(const Duration(milliseconds: 500));
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer starts with fields collapsed and picks '
      'colors from a wheel', (tester) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor();
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-color-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));
    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    // The preview spinner never settles, so pump a fixed time instead.
    Future<void> settle() async {
      await tester.pump();
      await tester.pump(const Duration(milliseconds: 400));
    }

    await settle();

    // Fields start collapsed, with their names in the summary.
    expect(find.byKey(const Key('designerAddFieldButton')), findsNothing);
    expect(find.textContaining('{UserName}'), findsWidgets);
    await tester.tap(find.textContaining('Fields ('));
    await tester.pump();
    expect(find.byKey(const Key('designerAddFieldButton')), findsOneWidget);

    String backgroundText() => tester
        .widget<TextField>(find.byKey(const Key('designerBackgroundColor')))
        .controller!
        .text;
    expect(backgroundText(), '#1F3A5F');

    // The wheel picks hue and saturation; brightness is kept.
    final open = find.byTooltip('Open the color picker for background color');
    await tester.ensureVisible(open);
    await tester.tap(open);
    await settle();
    expect(find.byKey(const Key('colorPickerOpacity')), findsNothing);
    final wheel = tester.getRect(find.byKey(const Key('colorPickerWheel')));
    await tester.tapAt(wheel.centerRight - const Offset(1, 0));
    await tester.pump();
    String hex() => tester
        .widget<TextField>(find.byKey(const Key('colorPickerHex')))
        .controller!
        .text;
    double slider(String key) =>
        tester.widget<Slider>(find.byKey(Key(key))).value;
    expect(slider('colorPickerHue'), closeTo(0, 1));
    expect(slider('colorPickerSaturation'), greaterThan(98));
    expect(slider('colorPickerBrightness'), closeTo(37.3, 0.1));
    expect(hex(), startsWith('#5F0'));

    // Cancel changes nothing.
    await tester.tap(find.byKey(const Key('colorPickerCancel')));
    await settle();
    expect(backgroundText(), '#1F3A5F');

    // A preset, then Apply, sets the color as one undoable step.
    await tester.tap(open);
    await settle();
    await tester.tap(find.byKey(const Key('colorPickerPreset-#FFD700')));
    await tester.pump();
    expect(hex(), '#FFD700');
    await tester.tap(find.byKey(const Key('colorPickerApply')));
    await settle();
    expect(backgroundText(), '#FFD700');
    await tester.tap(find.byKey(const Key('designerUndoButton')));
    await tester.pump();
    expect(backgroundText(), '#1F3A5F');

    // Text colors also offer opacity, written as #AARRGGBB. They are in each
    // line's style row, which opens with a click.
    final firstLineStyle = find.byKey(const Key('designerLineStyle-0-0'));
    await tester.ensureVisible(firstLineStyle);
    await tester.tap(firstLineStyle);
    await tester.pump();
    final textPicker = find.byTooltip('Open the color picker for text color');
    await tester.ensureVisible(textPicker.first);
    await tester.tap(textPicker.first);
    await settle();
    expect(find.byKey(const Key('colorPickerOpacity')), findsOneWidget);
    await tester.enterText(
      find.byKey(const Key('colorPickerHex')),
      '#80FF0000',
    );
    await tester.pump();
    expect(
      tester.widget<Slider>(find.byKey(const Key('colorPickerOpacity'))).value,
      closeTo(50.2, 0.1),
    );
    await tester.tap(find.byKey(const Key('colorPickerApply')));
    await settle();
    expect(find.text('#80FF0000'), findsOneWidget);

    // Readability: blur behind the text, and a box with its own opacity.
    final blur = find.byKey(const Key('blockBlur-0'));
    await tester.ensureVisible(blur);
    await tester.pump();
    expect(tester.widget<Slider>(blur).value, 0);
    tester.widget<Slider>(blur).onChanged!(60);
    await tester.pump();
    expect(tester.widget<Slider>(blur).value, 60);
    expect(find.byKey(const Key('blockBoxOpacity-0')), findsNothing);
    final box = find.byKey(const Key('blockBox-0'));
    await tester.ensureVisible(box);
    await tester.tap(box);
    await tester.pump();
    final opacity = find.byKey(const Key('blockBoxOpacity-0'));
    expect(tester.widget<Slider>(opacity).value, 50);
    expect(find.text('Box color'), findsWidgets);
    tester.widget<Slider>(opacity).onChanged!(75);
    await tester.pump();
    expect(tester.widget<Slider>(opacity).value, 75);
    // Each setting is its own Undo step.
    await tester.tap(find.byKey(const Key('designerUndoButton')));
    await tester.pump();
    expect(tester.widget<Slider>(opacity).value, 50);
    await tester.tap(find.byKey(const Key('designerUndoButton')));
    await tester.pump();
    expect(opacity, findsNothing);
    await tester.tap(find.byKey(const Key('designerUndoButton')));
    await tester.pump();
    expect(tester.widget<Slider>(blur).value, 0);
    await tester.pump(const Duration(milliseconds: 800));
    expect(tester.takeException(), isNull);
  });

  testWidgets('dragging a block over another keeps the dragged one selected', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor(
      layoutJson:
          '{"width":1920,"height":1080,"blocks":['
          '{"left":760,"top":378.6,"width":400,"height":150},'
          '{"left":1600,"top":850,"width":272,"height":165.2}]}',
    );
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-order-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));
    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    for (var i = 0; i < 100; i++) {
      await tester.runAsync(
        () => Future<void>.delayed(const Duration(milliseconds: 20)),
      );
      await tester.pump(const Duration(milliseconds: 700));
      if (find
          .byKey(const Key('designerPreviewBlock-1'))
          .evaluate()
          .isNotEmpty) {
        break;
      }
    }

    // Drag block 1 so it covers block 2, which comes later in the layout.
    final target = tester.getCenter(
      find.byKey(const Key('designerPreviewBlock-1')),
    );
    final start = tester.getCenter(
      find.byKey(const Key('designerPreviewBlock-0')),
    );
    final first = await tester.startGesture(start);
    await first.moveBy(const Offset(0, 20));
    await first.moveTo(target);
    await first.up();
    await tester.pump();
    expect(find.text('Text block 1 (selected)'), findsOneWidget);

    // Pressing on the overlap grabs the selected block, not the one below.
    final second = await tester.startGesture(target);
    await second.moveBy(const Offset(-30, 0));
    await tester.pump();
    expect(find.text('Text block 1 (selected)'), findsOneWidget);
    expect(find.text('Text block 2 (selected)'), findsNothing);
    await second.up();
    await tester.pump();
    expect(find.text('Text block 1 (selected)'), findsOneWidget);
    await tester.pump(const Duration(milliseconds: 500));
    expect(tester.takeException(), isNull);
  });

  testWidgets('wallpaper designer edits text in the preview and picks fonts', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1600, 1100);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor(
      layoutJson:
          '{"width":1920,"height":1080,"blocks":['
          '{"left":760,"top":378.6,"width":400,"height":150},'
          '{"left":1600,"top":850,"width":272,"height":165.2}]}',
    );
    final work = await tester.runAsync(
      () => Directory.systemTemp.createTemp('designer-edit-test-'),
    );
    addTearDown(() => _deleteWorkFolder(tester, work!));
    await tester.pumpWidget(
      MaterialApp(
        home: WallpaperDesignerPage(
          projectRoot: r'C:\Project',
          defaultParent: work!.path,
          directoryPicker: (_) async => null,
          imagePicker: (_) async => null,
          rendererFactory: (root) => WallpaperOverlayRenderer(
            projectRoot: root,
            executor: executor,
            workDirectory: work,
          ),
        ),
      ),
    );
    Future<void> settlePreview(int renders) async {
      for (var i = 0; i < 100; i++) {
        await tester.runAsync(
          () => Future<void>.delayed(const Duration(milliseconds: 20)),
        );
        await tester.pump(const Duration(milliseconds: 300));
        if (executor.previewBlockCounts.length >= renders &&
            find
                .byKey(const Key('designerPreviewBlock-1'))
                .evaluate()
                .isNotEmpty) {
          return;
        }
      }
    }

    await settlePreview(1);
    expect(executor.previewBlockCounts.last, 2);

    // Double-click a block to type in it; the preview leaves that block out.
    final block = find.byKey(const Key('designerPreviewBlock-0'));
    await tester.tap(block);
    await tester.pump(const Duration(milliseconds: 50));
    await tester.tap(block);
    await tester.pump();
    final editor = find.byKey(const Key('designerInlineEditor'));
    expect(editor, findsOneWidget);
    final rendersBefore = executor.previewBlockCounts.length;
    await settlePreview(rendersBefore + 1);
    expect(executor.previewBlockCounts.last, 1);

    // Each line typed becomes a block line; new lines copy the last style.
    await tester.enterText(editor, 'Hello\nSecond line\nThird');
    await tester.pump();
    String blockText() => tester
        .widget<TextField>(find.byKey(const Key('designerBlockText-0')))
        .controller!
        .text;
    expect(blockText(), 'Hello\nSecond line\nThird');
    expect(find.byKey(const Key('designerLineStyle-0-2')), findsOneWidget);
    expect(find.textContaining('Wallpaper designer (unsaved)'), findsOneWidget);

    // Escape finishes, and the block is drawn again.
    await tester.sendKeyEvent(LogicalKeyboardKey.escape);
    await tester.pump();
    expect(editor, findsNothing);
    final rendersAfter = executor.previewBlockCounts.length;
    await settlePreview(rendersAfter + 1);
    expect(executor.previewBlockCounts.last, 2);

    // Removing lines in the preview removes them from the block.
    await tester.tap(block);
    await tester.pump(const Duration(milliseconds: 50));
    await tester.tap(block);
    await tester.pump();
    await tester.enterText(editor, 'Only line');
    await tester.pump();
    expect(blockText(), 'Only line');
    expect(find.byKey(const Key('designerLineStyle-0-1')), findsNothing);
    await tester.sendKeyEvent(LogicalKeyboardKey.escape);
    await tester.pump();

    // Standard fonts are listed; others can be typed. (The preview spinner
    // never settles under fake time, so pump fixed durations.)
    await settlePreview(executor.previewBlockCounts.length + 1);
    Future<void> settleMenu() async {
      await tester.pump();
      await tester.pump(const Duration(milliseconds: 500));
    }

    final font = find.byKey(const Key('designerLineFont-0-0'));
    await tester.ensureVisible(font);
    await tester.pump();
    await tester.tap(font);
    await settleMenu();
    await tester.tap(find.text('Georgia').last);
    await settleMenu();
    expect(
      find.descendant(of: font, matching: find.text('Georgia')),
      findsOneWidget,
    );
    await tester.tap(font);
    await settleMenu();
    await tester.tap(find.text('Other font…').last);
    await settleMenu();
    await tester.enterText(
      find.widgetWithText(TextField, 'Font name'),
      'Contoso Sans',
    );
    await tester.pump();
    expect(
      find.descendant(of: font, matching: find.text('Other font…')),
      findsOneWidget,
    );

    // Typing several lines in the side panel adds lines that copy the style
    // of the line above; each line's style row can be expanded.
    final text = find.byKey(const Key('designerBlockText-0'));
    await tester.ensureVisible(text);
    await tester.enterText(text, 'First\nSecond');
    await tester.pump();
    final secondStyle = find.byKey(const Key('designerLineStyle-0-1'));
    expect(secondStyle, findsOneWidget);
    expect(find.textContaining('Contoso Sans ·'), findsNWidgets(2));
    expect(find.byKey(const Key('designerLineFont-0-1')), findsNothing);
    await tester.ensureVisible(secondStyle);
    await tester.tap(secondStyle);
    await tester.pump();
    expect(find.byKey(const Key('designerLineFont-0-1')), findsOneWidget);
    await tester.pump(const Duration(milliseconds: 500));
    expect(tester.takeException(), isNull);
  });

  testWidgets('registry browser navigates like Registry Editor', (
    tester,
  ) async {
    tester.view.physicalSize = const Size(1400, 1000);
    tester.view.devicePixelRatio = 1;
    addTearDown(tester.view.resetPhysicalSize);
    addTearDown(tester.view.resetDevicePixelRatio);
    final executor = FakeRendererExecutor(
      registry: {
        r'HKEY_LOCAL_MACHINE\SOFTWARE':
            '\r\nHKEY_LOCAL_MACHINE\\SOFTWARE\r\n'
            'HKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\r\n'
            'HKEY_LOCAL_MACHINE\\SOFTWARE\\Microsoft\r\n',
        r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso':
            '\r\nHKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\r\n'
            '    (Default)    REG_SZ    \r\n'
            '    AssetTag    REG_SZ    A-1234\r\n'
            '    Build Number    REG_DWORD    0x2a\r\n\r\n'
            'HKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\\Inventory\r\n',
        r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso\Inventory': '\r\n',
      },
    );
    RegistryBrowserResult? picked;
    await tester.pumpWidget(
      MaterialApp(
        home: Builder(
          builder: (context) => TextButton(
            onPressed: () async {
              picked = await showRegistryBrowser(
                context,
                executor: executor,
                // Missing on this PC, so it opens the nearest parent.
                path: r'SOFTWARE\Missing\Key',
              );
            },
            child: const Text('Browse'),
          ),
        ),
      ),
    );
    await tester.tap(find.text('Browse'));
    await tester.pumpAndSettle();
    String location() =>
        tester.widget<Text>(find.byKey(const Key('registryLocation'))).data!;
    expect(location(), r'HKEY_LOCAL_MACHINE\SOFTWARE');
    expect(find.byKey(const Key('registrySubkey-Contoso')), findsOneWidget);

    await tester.tap(find.byKey(const Key('registrySubkey-Contoso')));
    await tester.pumpAndSettle();
    expect(location(), r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso');
    expect(find.byKey(const Key('registryValue-(Default)')), findsOneWidget);
    expect(find.byKey(const Key('registryValue-Build Number')), findsOneWidget);
    expect(find.textContaining('A-1234'), findsOneWidget);
    expect(
      tester
          .widget<FilledButton>(find.byKey(const Key('registryUseValueButton')))
          .onPressed,
      isNull,
      reason: 'a value must be selected first',
    );

    // Paste an address, then go back up.
    await tester.enterText(
      find.byKey(const Key('registryAddress')),
      r'Computer\HKEY_LOCAL_MACHINE\SOFTWARE\Contoso\Inventory',
    );
    await tester.testTextInput.receiveAction(TextInputAction.done);
    await tester.pumpAndSettle();
    expect(location(), r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso\Inventory');
    await tester.tap(find.byKey(const Key('registryUpButton')));
    await tester.pumpAndSettle();
    expect(location(), r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso');

    await tester.tap(find.byKey(const Key('registryValue-AssetTag')));
    await tester.pump();
    await tester.tap(find.byKey(const Key('registryUseValueButton')));
    await tester.pumpAndSettle();
    expect(picked?.hive, 'HKLM');
    expect(picked?.path, r'SOFTWARE\Contoso');
    expect(picked?.valueName, 'AssetTag');
    expect(picked?.view, 64);
    expect(
      executor.calls.where((call) => call.first == 'query'),
      everyElement(contains('/reg:64')),
    );
  });

  test('parses Wallpaper Overlay monitoring results and intent', () {
    final result = MonitoringPcResult.fromJson({
      'pc': 'PC-002',
      'online': true,
      'winrm': true,
      'cts_deployed': true,
      'audio_configured': true,
      'display_configured': true,
      'logout_shortcut': true,
      'reboot_shortcut': true,
      'wallpaper_overlay_deployed': false,
      'wallpaper_overlay_renderer': true,
      'wallpaper_overlay_config': true,
      'wallpaper_overlay_background': true,
      'wallpaper_overlay_startup': false,
      'wallpaper_overlay_startup_method': '',
      'audio_device_cmdlets_versions': ['3.3'],
      'display_config_versions': ['6.0.1'],
      'deployment_intent': {
        'recorded_at': '2026-12-01T00:00:00Z',
        'audio_recall': true,
        'display_recall': true,
        'bginfo_install': false,
        'desktop_shortcuts': true,
        'wallpaper_overlay_install': true,
      },
    });

    expect(result.wallpaperOverlayRenderer, isTrue);
    expect(result.wallpaperOverlayStartup, isFalse);
    expect(result.deploymentIntent?.wallpaperOverlayInstall, isTrue);
    // Requested but not running at login: not healthy.
    expect(isHealthyMonitoringResult(result), isFalse);

    final older = MonitoringPcResult.fromJson({
      'pc': 'PC-003',
      'online': true,
      'winrm': true,
      'cts_deployed': true,
      'audio_configured': true,
      'display_configured': true,
      'logout_shortcut': true,
      'reboot_shortcut': true,
      'audio_device_cmdlets_versions': ['3.3'],
      'display_config_versions': ['6.0.1'],
      'deployment_intent': {
        'recorded_at': '2025-01-01T00:00:00Z',
        'bginfo_install': false,
      },
    });
    // Records from before Wallpaper Overlay never requested it.
    expect(older.deploymentIntent?.wallpaperOverlayInstall, isFalse);
    expect(isHealthyMonitoringResult(older), isTrue);
  });
}
