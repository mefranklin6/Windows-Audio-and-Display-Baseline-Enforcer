import 'dart:io';

import 'package:flutter/material.dart';
import 'package:flutter/semantics.dart';
import 'package:flutter_test/flutter_test.dart';

import 'package:deployment_orchestrator_app/app_settings.dart';
import 'package:deployment_orchestrator_app/configuration_backup.dart';
import 'package:deployment_orchestrator_app/main.dart';
import 'package:deployment_orchestrator_app/log_management.dart';
import 'package:deployment_orchestrator_app/native_orchestrator.dart';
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
}) {
  return DeploymentOrchestratorApp(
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
const _tinyPng = <int>[
  0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 0x00, 0x00, 0x00, 0x0D, //
  0x49, 0x48, 0x44, 0x52, 0x00, 0x00, 0x00, 0x01, 0x00, 0x00, 0x00, 0x01,
  0x08, 0x06, 0x00, 0x00, 0x00, 0x1F, 0x15, 0xC4, 0x89, 0x00, 0x00, 0x00,
  0x0D, 0x49, 0x44, 0x41, 0x54, 0x78, 0x9C, 0x63, 0x00, 0x01, 0x00, 0x00,
  0x05, 0x00, 0x01, 0x0D, 0x0A, 0x2D, 0xB4, 0x00, 0x00, 0x00, 0x00, 0x49,
  0x45, 0x4E, 0x44, 0xAE, 0x42, 0x60, 0x82,
];

/// Answers the execution policy check and preview renders without PowerShell.
class FakeRendererExecutor implements CommandExecutor {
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
  }) async {
    calls.add(arguments);
    final output = arguments.indexOf('-PreviewOutput');
    if (output >= 0) {
      File(arguments[output + 1]).writeAsBytesSync(_tinyPng);
      return const CommandResult(exitCode: 0, stdout: 'INFO: Preview written');
    }
    return const CommandResult(exitCode: 0);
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
    expect(find.text('Monitoring results'), findsOneWidget);
    expect(
      find.text(
        'Select the targets above, then choose Monitor to inspect them.',
      ),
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
    expect(monitor.label, contains('Monitor'));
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
    addTearDown(() => tester.runAsync(() => work!.delete(recursive: true)));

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
    await tester.ensureVisible(find.byKey(const Key('designerLineText-0-0')));
    await tester.pump();
    await tester.enterText(
      find.byKey(const Key('designerLineText-0-0')),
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
