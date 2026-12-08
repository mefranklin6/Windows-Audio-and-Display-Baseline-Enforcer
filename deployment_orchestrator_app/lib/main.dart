import 'dart:async';
import 'dart:convert';
import 'dart:io';

import 'package:file_selector/file_selector.dart';
import 'package:material_ui/material_ui.dart';
import 'package:flutter/services.dart';

import 'app_settings.dart';
import 'audio_configuration.dart';
import 'configuration_backup.dart';
import 'directory_pickers.dart';
import 'display_configuration.dart';
import 'log_buffer.dart';
import 'log_formatting.dart';
import 'log_management.dart';
import 'monitoring_report_export.dart';
import 'native_orchestrator.dart';
import 'pinned_modules.dart';
import 'target_directory.dart';
import 'update_checker.dart';
import 'wallpaper_designer.dart';
import 'wallpaper_overlay.dart';

void main() {
  runApp(const DeploymentOrchestratorApp());
}

typedef DirectoryPicker = Future<String?> Function(String initialDirectory);
typedef TargetFilePicker = Future<String?> Function(String initialDirectory);
typedef TargetFileLoader = Future<String> Function(String path);
typedef WebUrlLauncher = Future<void> Function(String url);
typedef BgInfoAssetValidator = Future<BgInfoFolderValidation> Function(
  Directory folder,
);

typedef WallpaperOverlayValidator =
    Future<WallpaperOverlayFolderValidation> Function(Directory folder);

const bgInfoDownloadUrl = 'https://download.sysinternals.com/files/BGInfo.zip';

Future<String?> _pickDirectory(String initialDirectory) {
  return getDirectoryPath(
    initialDirectory: initialDirectory,
    confirmButtonText: 'Select folder',
    canCreateDirectories: false,
  );
}

Future<String?> _pickTargetFile(String initialDirectory) async {
  final file = await openFile(initialDirectory: initialDirectory);
  return file?.path;
}

Future<String> _readTargetFile(String path) => File(path).readAsString();

const targetFileHelp = '''Target file format:

• Plain UTF-8 text
• One computer hostname per line
• Blank lines are allowed
• Lines beginning with # are comments
• Do not separate multiple computers with commas or semicolons

Example:
PC-001
CLASSROOM-02
# Temporarily excluded
localhost''';

const missingAvConfigurationHelp =
    "Ensure that display and audio settings are proper, then run 'SAVE_AV_SETTINGS.bat' either on the public desktop or in C:\\ProgramData\\CTS";

const applicationFilesHelp =
    'The installer configures this automatically. Change it only when running from source.';

const deploymentHistoryFolderHelp =
    'Stores shared deployment, uninstall, and backup records. UNC paths are supported.';

const configurationBackupFolderHelp =
    'Current versions use “latest”; replaced versions are kept in dated “old” folders.';

const configurationHardwareRestoreWarning =
    'If the audio or display hardware has changed since this backup was created, the restored configuration might not work as intended.';

class TargetFileValidation {
  const TargetFileValidation({required this.targets, required this.errors});

  final List<String> targets;
  final List<String> errors;

  bool get isValid => errors.isEmpty;
}

TargetFileValidation validateTargetFileContents(String contents) {
  final targets = <String>[];
  final errors = <String>[];
  final seen = <String>{};
  final lines = contents.split(RegExp(r'\r?\n'));
  final validCharacters = RegExp(r'^[A-Za-z0-9_.-]+$');

  for (var index = 0; index < lines.length; index++) {
    final target = lines[index].replaceFirst('\uFEFF', '').trim();
    if (target.isEmpty || target.startsWith('#')) continue;
    final lineNumber = index + 1;
    if (target.contains(',') || target.contains(';')) {
      errors.add(
        'Line $lineNumber contains multiple targets. Put each hostname on its own line.',
      );
      continue;
    }
    if (RegExp(r'\s').hasMatch(target)) {
      errors.add('Line $lineNumber contains whitespace inside the hostname.');
      continue;
    }
    if (!validCharacters.hasMatch(target)) {
      errors.add(
        'Line $lineNumber contains unsupported characters: “$target”. Use letters, numbers, hyphens, periods, or underscores.',
      );
      continue;
    }
    if (target.length > 253) {
      errors.add('Line $lineNumber is longer than 253 characters.');
      continue;
    }
    if (seen.add(target.toLowerCase())) targets.add(target);
  }

  if (targets.isEmpty && errors.isEmpty) {
    errors.add('Add at least one computer hostname.');
  }
  return TargetFileValidation(targets: targets, errors: errors);
}

const bgInfoFolderHelp = '''BGInfo folder: the folder containing your BGInfo assets. It can be located anywhere accessible from this computer.

Place the following in that folder:
• The latest BGInfo64.exe
• One .bgi configuration file
• One compatible image file (.jpg, .jpeg, .png, .bmp, or .gif)

Example: C:\\Deployment Assets\\BGInfo\\25_26''';

class BgInfoFolderValidation {
  const BgInfoFolderValidation(this.errors);

  const BgInfoFolderValidation.valid() : errors = const [];

  final List<String> errors;

  bool get isValid => errors.isEmpty;
}

Future<BgInfoFolderValidation> validateBgInfoFolder(Directory folder) async {
  final executables = <String>[];
  final configurations = <String>[];
  final images = <String>[];
  const imageExtensions = {'.jpg', '.jpeg', '.png', '.bmp', '.gif'};

  try {
    await for (final entity in folder.list(followLinks: false)) {
      if (entity is! File) continue;
      final name = entity.uri.pathSegments.last;
      final normalizedName = name.toLowerCase();
      if (normalizedName == 'bginfo64.exe') {
        executables.add(name);
      } else if (normalizedName.endsWith('.bgi')) {
        configurations.add(name);
      } else if (imageExtensions.any(normalizedName.endsWith)) {
        images.add(name);
      }
    }
  } on FileSystemException catch (error) {
    return BgInfoFolderValidation([
      'The folder could not be read: ${error.message}',
    ]);
  }

  String? singleFileError(
    List<String> files,
    String description,
    String requiredFile,
  ) {
    if (files.isEmpty) {
      return 'Add one $requiredFile for the $description.';
    }
    if (files.length > 1) {
      return 'Keep only one $requiredFile for the $description; found: ${files.join(', ')}.';
    }
    return null;
  }

  final errors = <String>[
    ?singleFileError(executables, 'BGInfo executable', 'BGInfo64.exe'),
    ?singleFileError(configurations, 'BGInfo configuration', '.bgi file'),
    ?singleFileError(
      images,
      'BGInfo background image',
      'compatible image (.jpg, .jpeg, .png, .bmp, or .gif)',
    ),
  ];
  return BgInfoFolderValidation(errors);
}

ThemeData buildAppTheme(Brightness brightness, {bool highContrast = false}) {
  final isDark = brightness == Brightness.dark;
  final scheme = ColorScheme.fromSeed(
    seedColor: isDark ? const Color(0xff8bb8e8) : const Color(0xff245b93),
    brightness: brightness,
    contrastLevel: highContrast ? 1 : 0.15,
  );
  final base = ThemeData(
    brightness: brightness,
    colorScheme: scheme,
    useMaterial3: true,
  );
  final controlShape = RoundedRectangleBorder(
    borderRadius: BorderRadius.circular(12),
  );
  return base.copyWith(
    scaffoldBackgroundColor: scheme.surfaceContainerLowest,
    focusColor: scheme.primary.withValues(alpha: 0.22),
    hoverColor: scheme.primary.withValues(alpha: 0.08),
    appBarTheme: AppBarTheme(
      elevation: 0,
      scrolledUnderElevation: 1,
      centerTitle: false,
      backgroundColor: scheme.surface,
      foregroundColor: scheme.onSurface,
      surfaceTintColor: scheme.surfaceTint,
    ),
    cardTheme: CardThemeData(
      elevation: 0,
      margin: EdgeInsets.zero,
      color: scheme.surfaceContainerLow,
      surfaceTintColor: Colors.transparent,
      shape: RoundedRectangleBorder(
        borderRadius: BorderRadius.circular(18),
        side: BorderSide(color: scheme.outlineVariant),
      ),
    ),
    dialogTheme: DialogThemeData(
      elevation: 8,
      backgroundColor: scheme.surfaceContainerLow,
      surfaceTintColor: Colors.transparent,
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(20)),
    ),
    inputDecorationTheme: InputDecorationTheme(
      filled: true,
      fillColor: scheme.surfaceContainerHighest.withValues(alpha: 0.5),
      contentPadding: const EdgeInsets.symmetric(horizontal: 16, vertical: 15),
      border: OutlineInputBorder(
        borderRadius: BorderRadius.circular(12),
        borderSide: BorderSide(color: scheme.outline),
      ),
      enabledBorder: OutlineInputBorder(
        borderRadius: BorderRadius.circular(12),
        borderSide: BorderSide(color: scheme.outlineVariant),
      ),
      focusedBorder: OutlineInputBorder(
        borderRadius: BorderRadius.circular(12),
        borderSide: BorderSide(color: scheme.primary, width: 2),
      ),
    ),
    filledButtonTheme: FilledButtonThemeData(
      style: FilledButton.styleFrom(
        minimumSize: const Size(0, 48),
        padding: const EdgeInsets.symmetric(horizontal: 18, vertical: 12),
        shape: controlShape,
        textStyle: const TextStyle(fontWeight: FontWeight.w600),
      ),
    ),
    outlinedButtonTheme: OutlinedButtonThemeData(
      style: OutlinedButton.styleFrom(
        minimumSize: const Size(0, 48),
        padding: const EdgeInsets.symmetric(horizontal: 18, vertical: 12),
        shape: controlShape,
        side: BorderSide(color: scheme.outline),
        textStyle: const TextStyle(fontWeight: FontWeight.w600),
      ),
    ),
    textButtonTheme: TextButtonThemeData(
      style: TextButton.styleFrom(
        minimumSize: const Size(0, 44),
        padding: const EdgeInsets.symmetric(horizontal: 14, vertical: 10),
        shape: controlShape,
        textStyle: const TextStyle(fontWeight: FontWeight.w600),
      ),
    ),
    iconButtonTheme: IconButtonThemeData(
      style: IconButton.styleFrom(
        minimumSize: const Size.square(44),
        shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
      ),
    ),
    dividerTheme: DividerThemeData(color: scheme.outlineVariant, space: 1),
    snackBarTheme: SnackBarThemeData(
      behavior: SnackBarBehavior.floating,
      backgroundColor: scheme.inverseSurface,
      contentTextStyle: TextStyle(color: scheme.onInverseSurface),
      shape: RoundedRectangleBorder(borderRadius: BorderRadius.circular(12)),
    ),
    tooltipTheme: TooltipThemeData(
      waitDuration: const Duration(milliseconds: 350),
      showDuration: const Duration(seconds: 5),
      decoration: BoxDecoration(
        color: scheme.inverseSurface,
        borderRadius: BorderRadius.circular(8),
      ),
      textStyle: TextStyle(color: scheme.onInverseSurface),
    ),
  );
}

class DeploymentOrchestratorApp extends StatefulWidget {
  const DeploymentOrchestratorApp({
    this.directoryPicker,
    this.targetFilePicker,
    this.targetFileLoader,
    this.webUrlLauncher,
    this.updateChecker,
    this.bgInfoAssetValidator,
    this.wallpaperOverlayValidator,
    this.designerDirectoryPicker,
    this.imagePicker,
    this.wallpaperRendererFactory,
    this.settingsStore,
    this.logSummaryReader,
    this.logCleaner,
    this.directoryExecutor,
    super.key,
  });

  final DirectoryPicker? directoryPicker;
  final TargetFilePicker? targetFilePicker;
  final TargetFileLoader? targetFileLoader;
  final WebUrlLauncher? webUrlLauncher;
  final UpdateChecker? updateChecker;
  final BgInfoAssetValidator? bgInfoAssetValidator;
  final WallpaperOverlayValidator? wallpaperOverlayValidator;
  final DirectoryPicker? designerDirectoryPicker;
  final WallpaperImagePicker? imagePicker;
  final WallpaperRendererFactory? wallpaperRendererFactory;
  final SettingsStore? settingsStore;
  final LogSummaryReader? logSummaryReader;
  final LogCleaner? logCleaner;

  /// Runs the Active Directory and Entra ID lookups; tests replace it.
  final CommandExecutor? directoryExecutor;

  @override
  State<DeploymentOrchestratorApp> createState() =>
      _DeploymentOrchestratorAppState();
}

class _DeploymentOrchestratorAppState extends State<DeploymentOrchestratorApp> {
  bool _darkMode = true;
  bool _settingsLoaded = false;
  Map<String, dynamic>? _initialSettings;
  late final SettingsStore _settingsStore;

  @override
  void initState() {
    super.initState();
    _settingsStore = widget.settingsStore ?? JsonSettingsStore.forCurrentUser();
    _loadSettings();
  }

  Future<void> _loadSettings() async {
    final settings = await _settingsStore.load();
    if (!mounted) return;
    setState(() {
      _initialSettings = settings;
      _darkMode = settings?['dark_mode'] as bool? ?? true;
      _settingsLoaded = true;
    });
  }

  Future<void> _saveSettings(Map<String, dynamic> settings) async {
    await _settingsStore.save(settings);
  }

  @override
  Widget build(BuildContext context) {
    return MaterialApp(
      debugShowCheckedModeBanner: false,
      title: 'Windows Audio and Display Baseline Enforcer Orchestrator',
      theme: buildAppTheme(Brightness.light),
      darkTheme: buildAppTheme(Brightness.dark),
      highContrastTheme: buildAppTheme(Brightness.light, highContrast: true),
      highContrastDarkTheme: buildAppTheme(Brightness.dark, highContrast: true),
      themeMode: _darkMode ? ThemeMode.dark : ThemeMode.light,
      home: _settingsLoaded
          ? DeploymentPage(
              darkMode: _darkMode,
              directoryPicker: widget.directoryPicker ?? _pickDirectory,
              targetFilePicker: widget.targetFilePicker ?? _pickTargetFile,
              targetFileLoader: widget.targetFileLoader ?? _readTargetFile,
              webUrlLauncher: widget.webUrlLauncher ?? openWebUrl,
              updateChecker: widget.updateChecker ?? checkForUpdates,
              bgInfoAssetValidator:
                  widget.bgInfoAssetValidator ?? validateBgInfoFolder,
              wallpaperOverlayValidator:
                  widget.wallpaperOverlayValidator ??
                  validateWallpaperOverlayFolder,
              designerDirectoryPicker:
                  widget.designerDirectoryPicker ??
                  pickWallpaperProfileDirectory,
              imagePicker: widget.imagePicker ?? pickWallpaperBackgroundImage,
              wallpaperRendererFactory: widget.wallpaperRendererFactory,
              initialSettings: _initialSettings,
              logSummaryReader:
                  widget.logSummaryReader ?? readLogStorageSummary,
              logCleaner: widget.logCleaner ?? clearLogFiles,
              directoryExecutor: widget.directoryExecutor,
              onSettingsChanged: _saveSettings,
              onToggleTheme: () => setState(() => _darkMode = !_darkMode),
            )
          : const Scaffold(body: Center(child: CircularProgressIndicator())),
    );
  }
}

/// The most targets processed at once. Each runs its own powershell.exe, so
/// very high values can exhaust memory on the admin PC.
const int maxWorkerLimit = 64;

enum TargetSource { file, direct, activeDirectory, entraId }

enum PcProgress { queued, running, complete, offline, warning, error, fatal }

enum MonitoringFilter {
  all,
  healthy,
  failedChecks,
  offline,
  winRmUnavailable,
  missingDeployment,
  missingAudioConfiguration,
  missingDisplayConfiguration,
  missingAudioOrDisplayConfiguration,
  missingLogoutShortcut,
  missingRebootShortcut,
  missingBgInfo,
  missingWallpaperOverlay,
  missingAudioDeviceCmdlets,
  missingDisplayConfig,
  audioDeviceCmdletsNotPinned,
  displayConfigNotPinned,
}

enum MonitoringComponentStatus { present, missing, notDeployed, unknown }

typedef _MonitoringViewKey = (
  List<MonitoringPcResult>,
  MonitoringFilter,
  String,
  String,
  PinnedModuleVersions?,
);

class _MonitoringView {
  const _MonitoringView({
    required this.key,
    required this.filteredResults,
    required this.filterCounts,
    required this.deviceNames,
    required this.anyRestorable,
  });

  final _MonitoringViewKey key;
  final List<MonitoringPcResult> filteredResults;
  final Map<MonitoringFilter, int> filterCounts;
  final Set<String> deviceNames;
  final bool anyRestorable;

  bool matches(_MonitoringViewKey other) =>
      identical(key.$1, other.$1) &&
      key.$2 == other.$2 &&
      key.$3 == other.$3 &&
      key.$4 == other.$4 &&
      identical(key.$5, other.$5);
}

bool shouldShowMissingAvConfigurationHelp(
  MonitoringComponentStatus audioStatus,
  MonitoringComponentStatus displayStatus,
) =>
    audioStatus == MonitoringComponentStatus.missing ||
    displayStatus == MonitoringComponentStatus.missing;

enum MonitoringExportFormat { csv, pdf }

enum TargetOperationIssueSeverity { warning, error }

class TargetOperationIssue {
  const TargetOperationIssue({
    required this.pc,
    required this.severity,
    required this.message,
  });

  final String pc;
  final TargetOperationIssueSeverity severity;
  final String message;
}

class TargetOperationIssueGroup {
  const TargetOperationIssueGroup({
    required this.severity,
    required this.message,
    required this.pcs,
  });

  final TargetOperationIssueSeverity severity;
  final String message;
  final List<String> pcs;
}

List<TargetOperationIssueGroup> groupTargetOperationIssues(
  Iterable<TargetOperationIssue> issues,
) {
  final grouped =
      <
        ({TargetOperationIssueSeverity severity, String message}),
        List<String>
      >{};
  for (final issue in issues) {
    final key = (severity: issue.severity, message: issue.message.trim());
    grouped.putIfAbsent(key, () => <String>[]).add(issue.pc);
  }

  final result = grouped.entries.map((entry) {
    final pcs = entry.value.toSet().toList()
      ..sort(
        (left, right) => left.toLowerCase().compareTo(right.toLowerCase()),
      );
    return TargetOperationIssueGroup(
      severity: entry.key.severity,
      message: entry.key.message,
      pcs: pcs,
    );
  }).toList();
  result.sort((left, right) {
    final severityComparison = right.severity.index.compareTo(
      left.severity.index,
    );
    if (severityComparison != 0) return severityComparison;
    final countComparison = right.pcs.length.compareTo(left.pcs.length);
    if (countComparison != 0) return countComparison;
    return left.message.toLowerCase().compareTo(right.message.toLowerCase());
  });
  return result;
}

String normalizeTargetOperationIssue(String pc, Object issue) {
  final message = issue.toString().trim();
  if (message.isEmpty) return 'An unknown error occurred.';
  final targetPattern = RegExp(
    '(^|[^A-Za-z0-9_.-])${RegExp.escape(pc)}(?=[^A-Za-z0-9_.-]|\$)',
    caseSensitive: false,
  );
  return message.replaceAllMapped(
    targetPattern,
    (match) => '${match.group(1)}<target>',
  );
}

bool shouldOfferBatchRestoreModes({
  required int selectedTargetCount,
  required int localConfigurationTargetCount,
  required bool onlyMissing,
}) =>
    !onlyMissing &&
    selectedTargetCount > 1 &&
    localConfigurationTargetCount > 1;

class _RestorePreparation {
  const _RestorePreparation({
    required this.versions,
    required this.targetState,
  });

  final List<BackupVersion> versions;
  final TargetConfigurationState targetState;
}

class DeploymentIntent {
  const DeploymentIntent({
    required this.recordedAt,
    required this.audioRecall,
    required this.displayRecall,
    required this.bgInfoInstall,
    required this.desktopShortcuts,
    this.wallpaperOverlayInstall = false,
  });

  factory DeploymentIntent.fromJson(Map<String, dynamic> json) {
    return DeploymentIntent(
      recordedAt: json['recorded_at'] as String? ?? '',
      audioRecall: json['audio_recall'] as bool? ?? true,
      displayRecall: json['display_recall'] as bool? ?? true,
      bgInfoInstall: json['bginfo_install'] as bool? ?? true,
      desktopShortcuts: json['desktop_shortcuts'] as bool? ?? true,
      // Records from before Wallpaper Overlay existed never requested it.
      wallpaperOverlayInstall:
          json['wallpaper_overlay_install'] as bool? ?? false,
    );
  }

  final String recordedAt;
  final bool audioRecall;
  final bool displayRecall;
  final bool bgInfoInstall;
  final bool desktopShortcuts;
  final bool wallpaperOverlayInstall;
}

class MonitoringReport {
  const MonitoringReport({required this.logFile, required this.pcs});

  factory MonitoringReport.fromJson(Map<String, dynamic> json) {
    return MonitoringReport(
      logFile: json['log_file'] as String? ?? '',
      pcs: (json['pcs'] as List<dynamic>? ?? const [])
          .map(
            (item) => MonitoringPcResult.fromJson(item as Map<String, dynamic>),
          )
          .toList(),
    );
  }

  final String logFile;
  final List<MonitoringPcResult> pcs;
}

class MonitoringPcResult {
  const MonitoringPcResult({
    required this.pc,
    required this.online,
    required this.winRm,
    required this.error,
    required this.scannedAt,
    required this.ctsDeployed,
    required this.audioConfigured,
    required this.displayConfigured,
    required this.logoutShortcut,
    required this.rebootShortcut,
    required this.bgInfoDeployed,
    required this.bgInfoExecutable,
    required this.bgInfoProfile,
    required this.bgInfoBackground,
    required this.bgInfoStartup,
    required this.bgInfoStartupMethod,
    this.wallpaperOverlayDeployed = false,
    this.wallpaperOverlayRenderer = false,
    this.wallpaperOverlayConfig = false,
    this.wallpaperOverlayBackground = false,
    this.wallpaperOverlayStartup = false,
    this.wallpaperOverlayStartupMethod = '',
    required this.audioDeviceCmdletsVersions,
    required this.displayConfigVersions,
    required this.audioConfiguration,
    required this.audioConfigurationError,
    required this.displayConfiguration,
    required this.displayConfigurationError,
    required this.deploymentIntent,
    required this.backupRecordedAt,
    required this.uninstallRecordedAt,
  });

  factory MonitoringPcResult.fromJson(Map<String, dynamic> json) {
    List<String> versions(String key) =>
        (json[key] as List<dynamic>? ?? const [])
            .map((item) => '$item')
            .toList();

    return MonitoringPcResult(
      pc: json['pc'] as String? ?? 'Unknown PC',
      online: json['online'] as bool? ?? false,
      winRm: json['winrm'] as bool? ?? false,
      error: json['error'] as String? ?? '',
      scannedAt: json['scanned_at'] as String? ?? '',
      ctsDeployed: json['cts_deployed'] as bool? ?? false,
      audioConfigured: json['audio_configured'] as bool? ?? false,
      displayConfigured: json['display_configured'] as bool? ?? false,
      logoutShortcut: json['logout_shortcut'] as bool? ?? false,
      rebootShortcut: json['reboot_shortcut'] as bool? ?? false,
      bgInfoDeployed: json['bginfo_deployed'] as bool? ?? false,
      bgInfoExecutable: json['bginfo_executable'] as bool? ?? false,
      bgInfoProfile: json['bginfo_profile'] as bool? ?? false,
      bgInfoBackground: json['bginfo_background'] as bool? ?? false,
      bgInfoStartup: json['bginfo_startup'] as bool? ?? false,
      bgInfoStartupMethod: json['bginfo_startup_method'] as String? ?? '',
      wallpaperOverlayDeployed:
          json['wallpaper_overlay_deployed'] as bool? ?? false,
      wallpaperOverlayRenderer:
          json['wallpaper_overlay_renderer'] as bool? ?? false,
      wallpaperOverlayConfig:
          json['wallpaper_overlay_config'] as bool? ?? false,
      wallpaperOverlayBackground:
          json['wallpaper_overlay_background'] as bool? ?? false,
      wallpaperOverlayStartup:
          json['wallpaper_overlay_startup'] as bool? ?? false,
      wallpaperOverlayStartupMethod:
          json['wallpaper_overlay_startup_method'] as String? ?? '',
      audioDeviceCmdletsVersions: versions('audio_device_cmdlets_versions'),
      displayConfigVersions: versions('display_config_versions'),
      audioConfiguration: _parseMonitoredAudioConfiguration(
        json['audio_configuration'],
      ),
      audioConfigurationError:
          json['audio_configuration_error'] as String? ?? '',
      displayConfiguration: json['display_configuration'] is Map
          ? DisplayConfiguration.fromJson(
              Map<String, dynamic>.from(json['display_configuration'] as Map),
            )
          : null,
      displayConfigurationError:
          json['display_configuration_error'] as String? ?? '',
      deploymentIntent: json['deployment_intent'] is Map<String, dynamic>
          ? DeploymentIntent.fromJson(
              json['deployment_intent'] as Map<String, dynamic>,
            )
          : null,
      backupRecordedAt: json['backup_recorded_at'] as String? ?? '',
      uninstallRecordedAt: json['uninstall_recorded_at'] as String? ?? '',
    );
  }

  final String pc;
  final bool online;
  final bool winRm;
  final String error;
  final String scannedAt;
  final bool ctsDeployed;
  final bool audioConfigured;
  final bool displayConfigured;
  final bool logoutShortcut;
  final bool rebootShortcut;
  final bool bgInfoDeployed;
  final bool bgInfoExecutable;
  final bool bgInfoProfile;
  final bool bgInfoBackground;
  final bool bgInfoStartup;
  final String bgInfoStartupMethod;
  final bool wallpaperOverlayDeployed;
  final bool wallpaperOverlayRenderer;
  final bool wallpaperOverlayConfig;
  final bool wallpaperOverlayBackground;
  final bool wallpaperOverlayStartup;
  final String wallpaperOverlayStartupMethod;
  final List<String> audioDeviceCmdletsVersions;
  final List<String> displayConfigVersions;
  final AudioConfigurationData? audioConfiguration;
  final String audioConfigurationError;
  final DisplayConfiguration? displayConfiguration;
  final String displayConfigurationError;
  final DeploymentIntent? deploymentIntent;
  final String backupRecordedAt;
  final String uninstallRecordedAt;

  bool get isUninstalled => uninstallRecordedAt.isNotEmpty && !ctsDeployed;
}

AudioConfigurationData? _parseMonitoredAudioConfiguration(Object? raw) {
  if (raw is! Map) return null;
  final configuration = Map<String, dynamic>.from(raw);
  final levels = configuration['levels'];
  final devices = configuration['devices'];
  if (levels is! Map || devices is! List) return null;
  try {
    return AudioConfigurationData.fromMaps(
      levels: Map<String, dynamic>.from(levels),
      devices: devices,
    );
  } on FormatException {
    return null;
  } on TypeError {
    return null;
  }
}

class UninstallReport {
  const UninstallReport({required this.logFile, required this.pcs});

  factory UninstallReport.fromJson(Map<String, dynamic> json) =>
      UninstallReport(
        logFile: json['log_file'] as String? ?? '',
        pcs: (json['pcs'] as List<dynamic>? ?? const [])
            .map(
              (item) =>
                  UninstallPcResult.fromJson(item as Map<String, dynamic>),
            )
            .toList(),
      );

  final String logFile;
  final List<UninstallPcResult> pcs;
}

class UninstallPcResult {
  const UninstallPcResult({
    required this.pc,
    required this.success,
    required this.error,
  });

  factory UninstallPcResult.fromJson(Map<String, dynamic> json) =>
      UninstallPcResult(
        pc: json['pc'] as String? ?? 'Unknown PC',
        success: json['success'] as bool? ?? false,
        error: json['error'] as String? ?? '',
      );

  final String pc;
  final bool success;
  final String error;
}

List<TextSpan> buildSeveritySpans(String text) {
  return buildLogSeveritySpans(text);
}

String filterDetailedLog(String output, {String? selectedPc}) {
  final pcMarker = selectedPc == null
      ? null
      : RegExp('(?:^|\\s)${RegExp.escape(selectedPc)}:');
  return output
      .split('\n')
      .where((line) => pcMarker == null || pcMarker.hasMatch(line))
      .join('\n');
}

/// Replaces results in [existing] with [refreshed] ones for the same PC
/// (ignoring case) and appends PCs that weren't there. Order is preserved.
List<MonitoringPcResult> mergeMonitoringResults(
  List<MonitoringPcResult> existing,
  List<MonitoringPcResult> refreshed,
) {
  final byPc = {
    for (final result in refreshed) result.pc.toLowerCase(): result,
  };
  final merged = <MonitoringPcResult>[];
  for (final result in existing) {
    merged.add(byPc.remove(result.pc.toLowerCase()) ?? result);
  }
  merged.addAll(byPc.values);
  return merged;
}

List<String> filterPcChoices(Iterable<String> pcs, String query) {
  final normalizedQuery = query.trim().toLowerCase();
  return pcs
      .where(
        (pc) =>
            normalizedQuery.isEmpty ||
            pc.toLowerCase().contains(normalizedQuery),
      )
      .toList();
}

List<String> monitoringDeviceNames(MonitoringPcResult result) {
  return <String>[
    ...?result.audioConfiguration?.devices
        .where(
          (device) =>
              device['Default'] == true ||
              device['DefaultCommunication'] == true,
        )
        .map((device) {
          final name = device['Name'] as String;
          final type = device['Type'] as String;
          return '$name ($type)';
        }),
    ...?result.displayConfiguration?.monitors.map(
      (monitor) => '${monitor.label} (Display)',
    ),
  ];
}

bool matchesMonitoringDeviceSearch(MonitoringPcResult result, String query) {
  final terms = query
      .trim()
      .toLowerCase()
      .split(RegExp(r'[\s,;|]+'))
      .where((term) => term.isNotEmpty);
  if (terms.isEmpty) return true;
  final inventory = monitoringDeviceNames(result).join(' ').toLowerCase();
  return terms.every(inventory.contains);
}

bool isHealthyMonitoringResult(MonitoringPcResult result) {
  if (!result.online ||
      !result.winRm ||
      !result.ctsDeployed ||
      result.isUninstalled) {
    return false;
  }
  final intent = result.deploymentIntent;
  bool presentOrNotRequested(bool present, bool? requested) =>
      present || requested == false;
  return presentOrNotRequested(result.audioConfigured, intent?.audioRecall) &&
      presentOrNotRequested(result.displayConfigured, intent?.displayRecall) &&
      presentOrNotRequested(result.logoutShortcut, intent?.desktopShortcuts) &&
      presentOrNotRequested(result.rebootShortcut, intent?.desktopShortcuts) &&
      presentOrNotRequested(result.bgInfoDeployed, intent?.bgInfoInstall) &&
      presentOrNotRequested(
        result.wallpaperOverlayDeployed,
        intent?.wallpaperOverlayInstall ?? false,
      ) &&
      presentOrNotRequested(
        result.audioDeviceCmdletsVersions.isNotEmpty,
        intent?.audioRecall,
      ) &&
      presentOrNotRequested(
        result.displayConfigVersions.isNotEmpty,
        intent?.displayRecall,
      );
}

Set<String> missingConfigurationFilesForRestore(MonitoringPcResult result) {
  if (!result.online ||
      !result.winRm ||
      !result.ctsDeployed ||
      result.isUninstalled) {
    return const {};
  }
  final intent = result.deploymentIntent;
  final missing = <String>{};
  if ((intent?.audioRecall ?? true) && !result.audioConfigured) {
    missing.addAll(audioConfigurationFileNames);
  }
  if ((intent?.displayRecall ?? true) && !result.displayConfigured) {
    missing.addAll(displayConfigurationFileNames);
  }
  return missing;
}

const allDeploymentScriptNames = <String>[
  'InstallAudioDeviceCmdlets.ps1',
  'InstallDisplayConfig.ps1',
  'InstallBGInfo.ps1',
  'InstallWallpaperOverlay.ps1',
  'Cleanup.ps1',
  'AddShortcuts.ps1',
];

String scriptFileName(String path) => path.split(RegExp(r'[\\/]')).last;

List<ScriptDeploymentResult> completeScriptStatusList(
  Iterable<ScriptDeploymentResult> reportedScripts,
) {
  final reportedByName = <String, ScriptDeploymentResult>{
    for (final script in reportedScripts)
      scriptFileName(script.name).toLowerCase(): script,
  };
  return [
    for (final scriptName in allDeploymentScriptNames)
      reportedByName[scriptName.toLowerCase()] ??
          ScriptDeploymentResult(
            name: scriptName,
            severity: 'not_deployed',
            messages: const [],
          ),
  ];
}

String truncateComputerName(String name) {
  if (name.length <= 15) return name;
  return '${name.substring(0, 12)}...';
}

class DeploymentReport {
  const DeploymentReport({required this.logFile, required this.pcs});

  factory DeploymentReport.fromJson(Map<String, dynamic> json) {
    return DeploymentReport(
      logFile: json['log_file'] as String? ?? '',
      pcs: (json['pcs'] as List<dynamic>? ?? const [])
          .map(
            (item) => PcDeploymentResult.fromJson(item as Map<String, dynamic>),
          )
          .toList(),
    );
  }

  final String logFile;
  final List<PcDeploymentResult> pcs;
}

class PcDeploymentResult {
  const PcDeploymentResult({
    required this.pc,
    required this.highestSeverity,
    required this.issues,
    required this.scripts,
  });

  factory PcDeploymentResult.fromJson(Map<String, dynamic> json) {
    return PcDeploymentResult(
      pc: json['pc'] as String? ?? 'Unknown PC',
      highestSeverity: json['highest_severity'] as String? ?? 'fatal',
      issues: (json['issues'] as List<dynamic>? ?? const [])
          .map((item) => DeploymentIssue.fromJson(item as Map<String, dynamic>))
          .toList(),
      scripts: (json['scripts'] as List<dynamic>? ?? const [])
          .map(
            (item) =>
                ScriptDeploymentResult.fromJson(item as Map<String, dynamic>),
          )
          .toList(),
    );
  }

  final String pc;
  final String highestSeverity;
  final List<DeploymentIssue> issues;
  final List<ScriptDeploymentResult> scripts;

  bool get hasProblems => highestSeverity.toLowerCase() != 'info';
}

class DeploymentIssue {
  const DeploymentIssue({
    required this.component,
    required this.severity,
    required this.message,
  });

  factory DeploymentIssue.fromJson(Map<String, dynamic> json) {
    return DeploymentIssue(
      component: json['component'] as String? ?? 'Deployment',
      severity: json['severity'] as String? ?? 'error',
      message: json['message'] as String? ?? 'Unknown failure',
    );
  }

  final String component;
  final String severity;
  final String message;
}

class ScriptDeploymentResult {
  const ScriptDeploymentResult({
    required this.name,
    required this.severity,
    required this.messages,
  });

  factory ScriptDeploymentResult.fromJson(Map<String, dynamic> json) {
    return ScriptDeploymentResult(
      name: json['name'] as String? ?? 'Unknown script',
      severity: json['severity'] as String? ?? 'error',
      messages: (json['messages'] as List<dynamic>? ?? const [])
          .map((message) => message.toString())
          .toList(),
    );
  }

  final String name;
  final String severity;
  final List<String> messages;
}

class DeploymentPage extends StatefulWidget {
  const DeploymentPage({
    required this.darkMode,
    required this.directoryPicker,
    required this.targetFilePicker,
    required this.targetFileLoader,
    required this.webUrlLauncher,
    required this.updateChecker,
    required this.bgInfoAssetValidator,
    this.wallpaperOverlayValidator = validateWallpaperOverlayFolder,
    this.designerDirectoryPicker = pickWallpaperProfileDirectory,
    this.imagePicker = pickWallpaperBackgroundImage,
    this.wallpaperRendererFactory,
    required this.initialSettings,
    required this.logSummaryReader,
    required this.logCleaner,
    this.directoryExecutor,
    required this.onSettingsChanged,
    required this.onToggleTheme,
    super.key,
  });

  final bool darkMode;
  final DirectoryPicker directoryPicker;
  final TargetFilePicker targetFilePicker;
  final TargetFileLoader targetFileLoader;
  final WebUrlLauncher webUrlLauncher;
  final UpdateChecker updateChecker;
  final BgInfoAssetValidator bgInfoAssetValidator;
  final WallpaperOverlayValidator wallpaperOverlayValidator;
  final DirectoryPicker designerDirectoryPicker;
  final WallpaperImagePicker imagePicker;
  final WallpaperRendererFactory? wallpaperRendererFactory;
  final Map<String, dynamic>? initialSettings;
  final LogSummaryReader logSummaryReader;
  final LogCleaner logCleaner;
  final CommandExecutor? directoryExecutor;
  final Future<void> Function(Map<String, dynamic>) onSettingsChanged;
  final VoidCallback onToggleTheme;

  @override
  State<DeploymentPage> createState() => _DeploymentPageState();
}

class _DeploymentPageState extends State<DeploymentPage> {
  late final TextEditingController _projectRootController;
  late final TextEditingController _targetsFilePathController;
  final TextEditingController _targetsController = TextEditingController();
  final TextEditingController _targetsFileController = TextEditingController();
  final TextEditingController _bgInfoFolderController = TextEditingController();
  final TextEditingController _wallpaperOverlayFolderController =
      TextEditingController();
  final TextEditingController _backupFolderController = TextEditingController();
  final TextEditingController _deploymentHistoryFolderController =
      TextEditingController();
  final TextEditingController _deploymentSearchController =
      TextEditingController();
  final TextEditingController _monitoringSearchController =
      TextEditingController();
  final TextEditingController _monitoringDeviceSearchController =
      TextEditingController();
  final TextEditingController _workersController = TextEditingController(
    text: '10',
  );
  final TextEditingController _logRetentionAmountController =
      TextEditingController(text: '30');
  final TextEditingController _adNameFilterController = TextEditingController();
  final ScrollController _pageScrollController = ScrollController();
  final ScrollController _outputScrollController = ScrollController();

  TargetSource _targetSource = TargetSource.file;
  ActiveDirectoryTargetQuery _adQuery = const ActiveDirectoryTargetQuery();
  EntraTargetGroup? _entraGroup;
  bool _entraIdEnabled = false;
  late final CommandExecutor _directoryExecutor =
      widget.directoryExecutor ?? ProcessCommandExecutor();
  bool _isQueryingDirectory = false;
  DirectoryQueryResult? _directoryPreview;
  TargetSource? _directoryPreviewSource;
  String? _targetSourceNote;
  bool _audioRecall = true;
  bool _displayRecall = true;
  bool _bgInfoInstall = false;
  bool _wallpaperOverlayInstall = false;
  bool _addDesktopShortcuts = true;
  bool _isRunning = false;
  bool _isMonitoring = false;
  bool _isUninstalling = false;
  bool _isBackingUp = false;
  bool _isRestoring = false;
  bool _isExportingMonitoringReport = false;
  bool _isUpdatingTargetsFile = false;
  bool _stopRequested = false;
  bool _monitorStopRequested = false;
  bool _checkingForUpdates = false;
  bool _installingUpdate = false;
  NativeOrchestrator? _deploymentOrchestrator;
  NativeOrchestrator? _monitoringOrchestrator;
  NativeOrchestrator? _uninstallOrchestrator;
  final LogBuffer _log = LogBuffer();
  Timer? _uiFlushTimer;
  final Map<Key, ScrollController> _tileGridScrollControllers = {};
  bool _deploymentResultsExpanded = true;
  bool _monitoringResultsExpanded = true;
  PinnedModuleVersions? _pinnedModules;
  Expando<Set<MonitoringFilter>> _monitoringFilterCache = Expando();
  _MonitoringView? _monitoringViewCache;
  String _status = 'Ready';
  String? _detailedLogPath;
  List<String> _knownTargets = const [];
  // Mutated in place while a run streams log lines; see _updateProgressFromLog.
  Map<String, PcProgress> _pcProgress = <String, PcProgress>{};
  Set<String> _finishedTargets = <String>{};
  Map<String, List<ScriptDeploymentResult>> _scriptResultsByPc = const {};
  String _monitorStatus = 'Ready';
  String _uninstallStatus = 'Ready';
  String _backupStatus = 'Ready';
  String _restoreStatus = 'Ready';
  String _lastActionStatus = 'Ready';
  DateTime _lastProgressAnnouncement = DateTime.fromMillisecondsSinceEpoch(0);
  int _backupProgressCompleted = 0;
  int _backupProgressTotal = 0;
  int _restoreProgressCompleted = 0;
  int _restoreProgressTotal = 0;
  String _configurationProgressVerb = 'processed';
  bool _configurationStopRequested = false;
  List<String> _monitorTargets = const [];
  Set<String> _monitorCompletedTargets = const {};
  List<MonitoringPcResult> _monitorResults = const [];
  MonitoringFilter _monitorFilter = MonitoringFilter.all;
  String _deploymentSearch = '';
  String _monitoringSearch = '';
  String _monitoringDeviceSearch = '';
  Timer? _settingsSaveTimer;
  bool _restoreBgInfoInstall = false;
  bool _restoreWallpaperOverlayInstall = false;
  LogRetentionSetting _logRetentionSetting = LogRetentionSetting.forever;
  int _logStorageRevision = 0;

  bool get _controlsLocked =>
      _isRunning ||
      _isMonitoring ||
      _isUninstalling ||
      _isBackingUp ||
      _isRestoring ||
      _isQueryingDirectory;

  @override
  void initState() {
    super.initState();
    final settings = widget.initialSettings;
    final savedRoot = settings?['project_root'] as String?;
    final sourceProjectRoot = _findSourceProjectRoot();
    final projectRoot =
        sourceProjectRoot ??
        (savedRoot?.trim().isNotEmpty == true &&
                _isProjectRoot(savedRoot!.trim()) &&
                !_isLegacyInstallPath(savedRoot.trim())
            ? savedRoot.trim()
            : _findProjectRoot());
    _projectRootController = TextEditingController(text: projectRoot);
    final savedTargetsFile = settings?['targets_file'] as String?;
    _targetsFilePathController = TextEditingController(
      text:
          savedTargetsFile?.trim().isNotEmpty == true &&
              !_isLegacyInstallPath(savedTargetsFile!.trim())
          ? savedTargetsFile.trim()
          : _join(projectRoot, 'targets.txt'),
    );
    _targetsController.text = settings?['direct_targets'] as String? ?? '';
    _bgInfoFolderController.text = settings?['bginfo_folder'] as String? ?? '';
    _wallpaperOverlayFolderController.text =
        settings?['wallpaper_overlay_folder'] as String? ?? '';
    _backupFolderController.text =
        settings?['backup_folder'] as String? ??
        _defaultBackupFolder(projectRoot);
    _deploymentHistoryFolderController.text =
        settings?['deployment_history_folder'] as String? ??
        _defaultDeploymentHistoryFolder(projectRoot);
    final savedWorkers = settings?['max_workers'];
    if (savedWorkers is int && savedWorkers > 0) {
      _workersController.text = savedWorkers.toString();
    } else if (savedWorkers is String && savedWorkers.trim().isNotEmpty) {
      _workersController.text = savedWorkers;
    }
    final savedRetention = settings?['log_retention_unit'] as String?;
    _logRetentionSetting = LogRetentionSetting.values.firstWhere(
      (value) => value.name == savedRetention,
      orElse: () => LogRetentionSetting.forever,
    );
    final savedRetentionAmount = settings?['log_retention_amount'];
    if (savedRetentionAmount is int && savedRetentionAmount > 0) {
      _logRetentionAmountController.text = savedRetentionAmount.toString();
    } else if (savedRetentionAmount is String &&
        int.tryParse(savedRetentionAmount) != null &&
        int.parse(savedRetentionAmount) > 0) {
      _logRetentionAmountController.text = savedRetentionAmount;
    }
    _adQuery = ActiveDirectoryTargetQuery.fromJson(
      settings?['ad_target_query'],
    );
    _adNameFilterController.text = _adQuery.nameFilter;
    _entraGroup = EntraTargetGroup.fromJson(settings?['entra_target_group']);
    _entraIdEnabled = settings?['entra_id_enabled'] as bool? ?? false;
    _targetSource = TargetSource.values.firstWhere(
      (source) => source.name == settings?['target_source'],
      orElse: () => TargetSource.file,
    );
    if (_targetSource == TargetSource.entraId && !_entraIdEnabled) {
      _targetSource = TargetSource.file;
    }
    _audioRecall = settings?['audio_recall'] as bool? ?? true;
    _displayRecall = settings?['display_recall'] as bool? ?? true;
    _addDesktopShortcuts = settings?['desktop_shortcuts'] as bool? ?? true;
    _restoreBgInfoInstall = settings?['bginfo_install'] as bool? ?? false;
    _restoreWallpaperOverlayInstall =
        settings?['wallpaper_overlay_install'] as bool? ?? false;
    // Only one wallpaper tool may run; prefer the overlay.
    if (_restoreWallpaperOverlayInstall) _restoreBgInfoInstall = false;
    WidgetsBinding.instance.addPostFrameCallback((_) {
      _loadTargetsFile(silent: true);
      _restoreBgInfoSetting();
      _restoreWallpaperOverlaySetting();
      unawaited(_enforceLogRetention());
      unawaited(_checkForUpdates(startup: true));
    });
  }

  Future<void> _restoreBgInfoSetting() async {
    if (!_restoreBgInfoInstall || !mounted) return;
    final valid = await _validateCurrentBgInfoFolder();
    if (!mounted) return;
    setState(() => _bgInfoInstall = valid);
    if (!valid) _scheduleSettingsSave();
  }

  Future<void> _restoreWallpaperOverlaySetting() async {
    if (!_restoreWallpaperOverlayInstall || !mounted) return;
    final valid = await _validateCurrentWallpaperOverlayFolder();
    if (!mounted) return;
    setState(() {
      _wallpaperOverlayInstall = valid;
      // Both set the wallpaper; a hand-edited settings file could enable both.
      if (valid) _bgInfoInstall = false;
    });
    if (!valid) _scheduleSettingsSave();
  }

  @override
  void dispose() {
    if (_settingsSaveTimer?.isActive ?? false) {
      _settingsSaveTimer!.cancel();
      unawaited(widget.onSettingsChanged(_settingsPayload()));
    }
    _uiFlushTimer?.cancel();
    _deploymentOrchestrator?.cancel();
    _monitoringOrchestrator?.cancel();
    _uninstallOrchestrator?.cancel();
    _log.dispose();
    for (final controller in _tileGridScrollControllers.values) {
      controller.dispose();
    }
    _projectRootController.dispose();
    _targetsFilePathController.dispose();
    _targetsController.dispose();
    _targetsFileController.dispose();
    _bgInfoFolderController.dispose();
    _wallpaperOverlayFolderController.dispose();
    _backupFolderController.dispose();
    _deploymentHistoryFolderController.dispose();
    _deploymentSearchController.dispose();
    _monitoringSearchController.dispose();
    _monitoringDeviceSearchController.dispose();
    _workersController.dispose();
    _logRetentionAmountController.dispose();
    _adNameFilterController.dispose();
    _pageScrollController.dispose();
    _outputScrollController.dispose();
    super.dispose();
  }

  Map<String, dynamic> _settingsPayload() {
    return {
      'dark_mode': widget.darkMode,
      'project_root': _projectRootController.text.trim(),
      'target_source': _targetSource.name,
      'targets_file': _targetsFilePathController.text.trim(),
      'direct_targets': _targetsController.text,
      'ad_target_query': _currentAdQuery.toJson(),
      if (_entraGroup != null) 'entra_target_group': _entraGroup!.toJson(),
      'entra_id_enabled': _entraIdEnabled,
      'audio_recall': _audioRecall,
      'display_recall': _displayRecall,
      'bginfo_install': _bgInfoInstall,
      'desktop_shortcuts': _addDesktopShortcuts,
      'bginfo_folder': _bgInfoFolderController.text.trim(),
      'wallpaper_overlay_install': _wallpaperOverlayInstall,
      'wallpaper_overlay_folder': _wallpaperOverlayFolderController.text.trim(),
      'backup_folder': _backupFolderController.text.trim(),
      'deployment_history_folder': _deploymentHistoryFolderController.text
          .trim(),
      'max_workers': int.tryParse(_workersController.text.trim()) ?? 10,
      'log_retention_unit': _logRetentionSetting.name,
      'log_retention_amount':
          int.tryParse(_logRetentionAmountController.text.trim()) ?? 30,
    };
  }

  Future<void> _enforceLogRetention() async {
    final amount = int.tryParse(_logRetentionAmountController.text.trim());
    if (amount == null || amount <= 0) return;
    final cutoff = logRetentionCutoff(
      DateTime.now(),
      amount,
      _logRetentionSetting,
    );
    if (cutoff == null) return;
    try {
      await widget.logCleaner(
        Directory(_join(_projectRootController.text.trim(), 'logs')),
        olderThan: cutoff,
      );
      if (mounted) setState(() => _logStorageRevision++);
    } on FileSystemException {
      // Retention cleanup is best-effort and must not prevent startup.
    }
  }

  void _scheduleSettingsSave() {
    _settingsSaveTimer?.cancel();
    _settingsSaveTimer = Timer(const Duration(milliseconds: 250), () async {
      try {
        await widget.onSettingsChanged(_settingsPayload());
      } on FileSystemException catch (error) {
        if (mounted) {
          _showErrorMessage('Could not save settings: ${error.message}');
        }
      }
    });
  }

  String _findProjectRoot() {
    final starts = <String>{
      Directory.current.absolute.path,
      File(Platform.resolvedExecutable).parent.absolute.path,
      if (Platform.environment['APPDATA'] case final appData?)
        _join(
          appData,
          'Windows Audio and Display Baseline Enforcer Orchestrator',
        ),
    };

    for (final start in starts) {
      var directory = Directory(start);
      for (var level = 0; level < 8; level++) {
        if (_isProjectRoot(directory.path)) {
          return directory.path;
        }
        final parent = directory.parent;
        if (parent.path == directory.path) break;
        directory = parent;
      }
    }
    return Directory.current.absolute.path;
  }

  String _defaultBackupFolder(String projectRoot) =>
      _join(_join(projectRoot, 'logs'), 'configuration_backups');

  String _defaultDeploymentHistoryFolder(String projectRoot) =>
      _join(projectRoot, 'logs');

  String get _deploymentHistoryRoot {
    final configured = _deploymentHistoryFolderController.text.trim();
    return configured.isEmpty
        ? _defaultDeploymentHistoryFolder(_projectRootController.text.trim())
        : configured;
  }

  String? _findSourceProjectRoot() {
    final starts = <String>{
      Directory.current.absolute.path,
      File(Platform.resolvedExecutable).parent.absolute.path,
    };
    for (final start in starts) {
      var directory = Directory(start);
      for (var level = 0; level < 8; level++) {
        if (_isSourceProjectRoot(directory.path)) return directory.path;
        final parent = directory.parent;
        if (parent.path == directory.path) break;
        directory = parent;
      }
    }
    return null;
  }

  bool _isProjectRoot(String path) =>
      File(_join(path, 'utility_scripts\\MonitorTarget.ps1')).existsSync() &&
      Directory(_join(path, 'installer_scripts')).existsSync();

  bool _isSourceProjectRoot(String path) =>
      _isProjectRoot(path) &&
      File(_join(path, 'deployment_orchestrator_app\\pubspec.yaml'))
          .existsSync();

  bool _isLegacyInstallPath(String path) {
    final localAppData = Platform.environment['LOCALAPPDATA'];
    if (localAppData == null || localAppData.isEmpty) return false;
    final legacyRoot = _join(
      _join(localAppData, 'Programs'),
      'Windows Audio and Display Baseline Enforcer',
    );
    final normalizedPath = File(path).absolute.path.toLowerCase();
    final normalizedRoot = Directory(legacyRoot).absolute.path.toLowerCase();
    return normalizedPath == normalizedRoot ||
        normalizedPath.startsWith('$normalizedRoot${Platform.pathSeparator}');
  }

  String _join(String parent, String child) =>
      '$parent${Platform.pathSeparator}$child';

  Future<void> _checkForUpdates({bool startup = false}) async {
    if (_checkingForUpdates || _installingUpdate || _controlsLocked) return;
    setState(() => _checkingForUpdates = true);
    try {
      final update = await widget.updateChecker();
      if (!mounted) return;
      if (startup && !update.updateAvailable) return;
      await showDialog<void>(
        context: context,
        builder: (dialogContext) => AlertDialog(
          title: Row(
            children: [
              Icon(
                update.updateAvailable
                    ? Icons.system_update_alt
                    : Icons.check_circle_outline,
              ),
              const SizedBox(width: 10),
              Text(
                update.updateAvailable
                    ? 'Update available'
                    : 'You are up to date',
              ),
            ],
          ),
          content: _buildUpdateDialogContent(dialogContext, update),
          actions: [
            if (update.updateAvailable)
              TextButton.icon(
                key: const Key('viewReleaseOnGitHubButton'),
                onPressed: () => _openReleasePage(update.releaseUrl),
                icon: const Icon(Icons.open_in_new),
                label: const Text('View on GitHub'),
              ),
            TextButton(
              onPressed: () => Navigator.of(dialogContext).pop(),
              child: const Text('Close'),
            ),
            if (update.updateAvailable && update.canInstall)
              FilledButton.icon(
                onPressed: () async {
                  Navigator.of(dialogContext).pop();
                  await _downloadAndInstallUpdate(update);
                },
                icon: const Icon(Icons.download_outlined),
                label: const Text('Install update'),
              ),
            if (update.updateAvailable && !update.canInstall)
              FilledButton.icon(
                onPressed: () async {
                  Navigator.of(dialogContext).pop();
                  await _openReleasePage(update.preferredUrl);
                },
                icon: const Icon(Icons.open_in_new),
                label: const Text('Open release'),
              ),
          ],
        ),
      );
    } on Object catch (error) {
      if (mounted && !startup) {
        _showErrorMessage('Could not check for updates: $error');
      }
    } finally {
      if (mounted) setState(() => _checkingForUpdates = false);
    }
  }

  Future<void> _openReleasePage(String url) async {
    try {
      await widget.webUrlLauncher(url);
    } on Object catch (error) {
      if (mounted) _showErrorMessage('Could not open the update: $error');
    }
  }

  Widget _buildUpdateDialogContent(
    BuildContext dialogContext,
    UpdateCheckResult update,
  ) {
    final summary = Text(
      update.updateAvailable
          ? update.canInstall
                ? 'Version ${update.latestVersion} is available. You have version ${update.currentVersion}.\n\n'
                      'The app will close while the update is installed, then reopen automatically.'
                : 'Version ${update.latestVersion} is available. You have version ${update.currentVersion}.'
          : 'Version ${update.currentVersion} is the latest release.',
    );
    final notes = update.updateAvailable
        ? formatReleaseNotes(update.releaseNotes)
        : const <ReleaseNoteLine>[];
    if (notes.isEmpty) return summary;

    final theme = Theme.of(dialogContext);
    final title = update.releaseName == null
        ? "What's new in ${update.latestVersion}"
        : "What's new in ${update.latestVersion}: ${update.releaseName}";
    return ConstrainedBox(
      constraints: BoxConstraints(
        maxWidth: 640,
        maxHeight: (MediaQuery.sizeOf(dialogContext).height - 260).clamp(
          200,
          520,
        ),
      ),
      child: Column(
        mainAxisSize: MainAxisSize.min,
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          summary,
          const SizedBox(height: 16),
          Semantics(
            header: true,
            child: Text(title, style: theme.textTheme.titleMedium),
          ),
          const SizedBox(height: 8),
          Flexible(
            child: Container(
              key: const Key('releaseNotes'),
              decoration: BoxDecoration(
                color: theme.colorScheme.surfaceContainerHighest,
                borderRadius: BorderRadius.circular(8),
                border: Border.all(color: theme.colorScheme.outlineVariant),
              ),
              child: Scrollbar(
                thumbVisibility: true,
                child: SingleChildScrollView(
                  padding: const EdgeInsets.all(12),
                  child: SelectionArea(
                    child: Column(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                        for (final line in notes)
                          _buildReleaseNoteLine(theme, line),
                      ],
                    ),
                  ),
                ),
              ),
            ),
          ),
        ],
      ),
    );
  }

  Widget _buildReleaseNoteLine(ThemeData theme, ReleaseNoteLine line) {
    return switch (line.kind) {
      ReleaseNoteKind.heading => Padding(
        padding: const EdgeInsets.only(top: 8, bottom: 4),
        child: Semantics(
          header: true,
          child: Text(
            line.text,
            style: theme.textTheme.titleSmall?.copyWith(
              fontWeight: FontWeight.w700,
            ),
          ),
        ),
      ),
      ReleaseNoteKind.bullet => Padding(
        padding: EdgeInsets.only(left: 4 + line.level * 16.0, bottom: 4),
        child: Row(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            const ExcludeSemantics(child: Text('•  ')),
            Expanded(child: Text(line.text)),
          ],
        ),
      ),
      ReleaseNoteKind.text => Padding(
        padding: const EdgeInsets.only(bottom: 4),
        child: Text(line.text),
      ),
    };
  }

  Future<void> _downloadAndInstallUpdate(UpdateCheckResult update) async {
    if (_installingUpdate) return;
    setState(() => _installingUpdate = true);
    final progress = ValueNotifier<double?>(null);
    Future<void>? progressDialog;
    var progressDialogOpen = false;
    if (mounted) {
      progressDialogOpen = true;
      progressDialog = showDialog<void>(
        context: context,
        barrierDismissible: false,
        builder: (dialogContext) => AlertDialog(
          title: const Text('Downloading update'),
          content: ValueListenableBuilder<double?>(
            valueListenable: progress,
            builder: (context, value, child) => Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  'Downloading and verifying version ${update.latestVersion}…',
                ),
                const SizedBox(height: 16),
                LinearProgressIndicator(value: value),
              ],
            ),
          ),
        ),
      );
    }
    try {
      final prepared = await downloadUpdate(
        update,
        onProgress: (received, total) {
          progress.value = total == null || total == 0
              ? null
              : received / total;
        },
      );
      if (mounted && progressDialogOpen) {
        Navigator.of(context, rootNavigator: true).pop();
        progressDialogOpen = false;
      }
      await progressDialog;
      await launchUpdate(prepared);
      exit(0);
    } on Object catch (error) {
      if (mounted) {
        if (progressDialogOpen) {
          Navigator.of(context, rootNavigator: true).pop();
          progressDialogOpen = false;
        }
        await progressDialog;
        _showErrorMessage('Could not install the update: $error');
      }
    } finally {
      progress.dispose();
      if (mounted) setState(() => _installingUpdate = false);
    }
  }

  Future<bool> _selectBgInfoFolder() async {
    final bgInfoRoot = Directory(
      _join(_projectRootController.text.trim(), 'BGInfo'),
    ).absolute;
    final currentValue = _bgInfoFolderController.text.trim();
    final initialDirectory = currentValue.isEmpty
        ? bgInfoRoot.path
        : _bgInfoDirectory(currentValue).absolute.path;
    final selectedPath = await widget.directoryPicker(initialDirectory);
    if (selectedPath == null || selectedPath.trim().isEmpty || !mounted) {
      return false;
    }

    final selected = Directory(selectedPath).absolute;
    final validation = await widget.bgInfoAssetValidator(selected);
    if (!validation.isValid) {
      if (mounted) await _showBgInfoAssetErrorDialog(validation);
      return false;
    }
    setState(() => _bgInfoFolderController.text = selected.path);
    _scheduleSettingsSave();
    return true;
  }

  Future<bool> _selectBackupFolder() async {
    final current = _backupFolderController.text.trim();
    final initial = current.isEmpty
        ? _defaultBackupFolder(_projectRootController.text.trim())
        : Directory(current).absolute.path;
    final selectedPath = await widget.directoryPicker(initial);
    if (selectedPath == null || selectedPath.trim().isEmpty || !mounted) {
      return false;
    }
    setState(() {
      _backupFolderController.text = Directory(selectedPath).absolute.path;
    });
    _scheduleSettingsSave();
    return true;
  }

  Future<bool> _selectDeploymentHistoryFolder() async {
    final current = _deploymentHistoryFolderController.text.trim();
    final initial = current.isEmpty
        ? _defaultDeploymentHistoryFolder(_projectRootController.text.trim())
        : Directory(current).absolute.path;
    final selectedPath = await widget.directoryPicker(initial);
    if (selectedPath == null || selectedPath.trim().isEmpty || !mounted) {
      return false;
    }
    setState(() {
      _deploymentHistoryFolderController.text = Directory(selectedPath)
          .absolute
          .path;
    });
    _scheduleSettingsSave();
    return true;
  }

  /// Resolves the targets for an operation from the selected source. Live
  /// sources (AD OU, Entra ID) are queried again every time. Returns null,
  /// after telling the user why, when there is nothing to run against.
  Future<List<String>?> _resolveOperationTargets() async {
    _targetSourceNote = null;
    switch (_targetSource) {
      case TargetSource.direct:
        final directTargets = _directTargets();
        if (directTargets.isEmpty) {
          _showActionNeededMessage('Enter at least one target PC.');
          return null;
        }
        return directTargets;
      case TargetSource.file:
        return _loadValidatedTargets();
      case TargetSource.activeDirectory:
      case TargetSource.entraId:
        final source = _targetSource;
        final result = await _queryDirectoryTargets(source);
        if (result == null || !mounted) return null;
        if (!result.ok) {
          _showErrorMessage(result.error!);
          return null;
        }
        if (result.targets.isEmpty) {
          _showActionNeededMessage(
            '${_directorySourceLabel(source)} returned no usable computers '
            '(${result.summary()}).',
          );
          return null;
        }
        _targetSourceNote =
            'INFO: Targets from ${_directorySourceLabel(source)}: '
            '${result.summary()}';
        return result.targets;
    }
  }

  /// Writes the note about where live targets came from into the current
  /// run's log. Call after the run has cleared the log.
  void _logTargetSourceNote() {
    final note = _targetSourceNote;
    _targetSourceNote = null;
    if (note != null) _appendOutput(note, updateProgress: false);
  }

  String _directorySourceLabel(TargetSource source) {
    return source == TargetSource.entraId
        ? 'Entra ID group ${_entraGroup?.name ?? ''}'.trim()
        : 'AD OU ${_currentAdQuery.describe()}'.trim();
  }

  ActiveDirectoryTargetQuery get _currentAdQuery =>
      _adQuery.copyWith(nameFilter: _adNameFilterController.text.trim());

  /// Queries the AD OU or Entra ID group and keeps the result as the preview.
  /// Returns null when the source isn't set up yet (the user is told why).
  Future<DirectoryQueryResult?> _queryDirectoryTargets(
    TargetSource source,
  ) async {
    final root = _projectRootController.text.trim();
    final isEntra = source == TargetSource.entraId;
    final script = isEntra ? 'QueryEntraId.ps1' : 'QueryActiveDirectory.ps1';
    if (!File(_join(root, 'utility_scripts\\$script')).existsSync()) {
      _showErrorMessage('utility_scripts\\$script was not found.');
      return null;
    }
    final query = _currentAdQuery;
    final group = _entraGroup;
    if (isEntra && group == null) {
      _showActionNeededMessage('Choose an Entra ID group first.');
      return null;
    }
    if (!isEntra && query.searchBase.trim().isEmpty) {
      _showActionNeededMessage('Choose an Active Directory OU first.');
      return null;
    }
    setState(() {
      _isQueryingDirectory = true;
      _lastActionStatus = isEntra
          ? 'Querying Entra ID…'
          : 'Querying Active Directory…';
    });
    try {
      final result = isEntra
          ? await EntraIdClient(
              executor: _directoryExecutor,
              projectRoot: root,
            ).queryDevices(group!)
          : await ActiveDirectoryClient(
              executor: _directoryExecutor,
              projectRoot: root,
            ).queryComputers(query);
      if (mounted) {
        setState(() {
          _directoryPreview = result;
          _directoryPreviewSource = source;
          _lastActionStatus = result.ok
              ? '${_directorySourceLabel(source)}: ${result.summary()}'
              : 'Directory query failed: ${result.error}';
        });
      }
      return result;
    } finally {
      if (mounted) setState(() => _isQueryingDirectory = false);
    }
  }

  Future<void> _previewDirectoryTargets() async {
    if (_controlsLocked) return;
    FocusManager.instance.primaryFocus?.unfocus();
    await _queryDirectoryTargets(_targetSource);
  }

  /// Copies the previewed directory targets into the targets file editor. The
  /// file is not written until the user presses Save.
  void _copyDirectoryPreviewToFile() {
    final preview = _directoryPreview;
    if (preview == null || !preview.ok || preview.targets.isEmpty) return;
    final label = _directorySourceLabel(
      _directoryPreviewSource ?? _targetSource,
    );
    setState(() {
      _targetsFileController.text =
          '# From $label\n${preview.targets.join('\n')}\n';
      _targetSource = TargetSource.file;
    });
    _scheduleSettingsSave();
    _showSuccessMessage(
      'Copied ${preview.targets.length} PC(s) into the targets file editor. '
      'Press Save to write the file.',
    );
  }

  Future<void> _browseActiveDirectoryOu() async {
    final dn = await showOuBrowser(
      context,
      client: ActiveDirectoryClient(
        executor: _directoryExecutor,
        projectRoot: _projectRootController.text.trim(),
      ),
      initialDn: _adQuery.searchBase,
    );
    if (dn == null || !mounted) return;
    setState(() {
      _adQuery = _adQuery.copyWith(searchBase: dn);
      _directoryPreview = null;
    });
    _scheduleSettingsSave();
  }

  Future<void> _chooseEntraGroup() async {
    final group = await showEntraGroupPicker(
      context,
      client: EntraIdClient(
        executor: _directoryExecutor,
        projectRoot: _projectRootController.text.trim(),
      ),
    );
    if (group == null || !mounted) return;
    setState(() {
      _entraGroup = group;
      _directoryPreview = null;
    });
    _scheduleSettingsSave();
  }

  Future<void> _runConfigurationWorkers(
    List<String> targets,
    int maxWorkers,
    Future<void> Function(String pc) operation,
  ) async {
    var next = 0;

    Future<void> worker() async {
      while (!_configurationStopRequested) {
        final index = next++;
        if (index >= targets.length) return;
        await operation(targets[index]);
      }
    }

    final workerCount = maxWorkers < targets.length
        ? maxWorkers
        : targets.length;
    await Future.wait(List.generate(workerCount, (_) => worker()));
  }

  Future<void> _startBackup({List<String>? targetsOverride}) async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return;
    }
    final workers = int.tryParse(_workersController.text.trim());
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return;
    }
    final targets = targetsOverride ?? await _resolveOperationTargets();
    if (targets == null || targets.isEmpty || !mounted) return;
    if (_backupFolderController.text.trim().isEmpty &&
        !await _selectBackupFolder()) {
      return;
    }
    final root = _backupFolderController.text.trim();
    final repository = const ConfigurationBackupRepository();
    final service = ConfigurationBackupService(
      projectRoot: _projectRootController.text.trim(),
      historyRoot: _deploymentHistoryRoot,
    );
    final existingSet = <String>{};
    final issues = <TargetOperationIssue>[];
    final unavailablePcs = <String>{};
    var checked = 0;
    setState(() {
      _isBackingUp = true;
      _configurationStopRequested = false;
      _configurationProgressVerb = 'checked';
      _backupProgressCompleted = 0;
      _backupProgressTotal = targets.length;
      _backupStatus = 'Checking ${targets.length} target(s)…';
      _lastActionStatus = 'Backup: $_backupStatus';
    });

    await _runConfigurationWorkers(targets, workers, (pc) async {
      try {
        if (!await service.canReachTarget(pc)) {
          issues.add(
            TargetOperationIssue(
              pc: pc,
              severity: TargetOperationIssueSeverity.error,
              message: 'Target is offline or SMB is unavailable.',
            ),
          );
          unavailablePcs.add(pc.toLowerCase());
        } else if (await repository.hasBackup(root, pc)) {
          existingSet.add(pc.toLowerCase());
        }
      } on Object catch (error) {
        issues.add(
          TargetOperationIssue(
            pc: pc,
            severity: TargetOperationIssueSeverity.error,
            message: normalizeTargetOperationIssue(pc, error),
          ),
        );
        unavailablePcs.add(pc.toLowerCase());
      }
      checked++;
      if (mounted) {
        setState(() {
          _backupProgressCompleted = checked;
          if (!_configurationStopRequested) {
            _backupStatus = 'Checking targets… $checked of ${targets.length}';
            _announceProgress('Backup: $_backupStatus');
          }
        });
      }
    });
    if (!mounted) return;
    if (_configurationStopRequested) {
      setState(() {
        _isBackingUp = false;
        _backupStatus =
            'Backup stopped · $checked of ${targets.length} checked';
        _lastActionStatus = 'Backup: $_backupStatus';
      });
      return;
    }

    final existing = targets
        .where((pc) => existingSet.contains(pc.toLowerCase()))
        .toList();

    var policy = BackupConflictPolicy.overwriteAll;
    if (existing.isNotEmpty) {
      final selected = await showDialog<BackupConflictPolicy>(
        context: context,
        builder: (dialogContext) => AlertDialog(
          title: const Row(
            children: [
              Icon(Icons.history_rounded),
              SizedBox(width: 10),
              Text('Existing backups found'),
            ],
          ),
          content: SizedBox(
            width: 520,
            child: Text(
              '${existing.length} selected PC(s) already have a current backup. '
              'Overwritten backups will be retained in a dated old folder.\n\n'
              '${existing.join(', ')}',
            ),
          ),
          actions: [
            TextButton(
              onPressed: () => Navigator.of(dialogContext).pop(),
              child: const Text('Cancel'),
            ),
            OutlinedButton(
              key: const Key('backupNewPcsOnlyButton'),
              onPressed: () =>
                  Navigator.of(dialogContext)
                      .pop(BackupConflictPolicy.missingPcsOnly),
              child: const Text('Only PCs without backups'),
            ),
            FilledButton(
              key: const Key('backupOverwriteAllButton'),
              onPressed: () =>
                  Navigator.of(dialogContext)
                      .pop(BackupConflictPolicy.overwriteAll),
              child: const Text('Overwrite all'),
            ),
          ],
        ),
      );
      if (selected == null || !mounted) {
        if (mounted) {
          setState(() {
            _isBackingUp = false;
            _backupStatus = 'Backup cancelled';
            _lastActionStatus = 'Backup: $_backupStatus';
          });
        }
        return;
      }
      policy = selected;
    }

    setState(() {
      _configurationProgressVerb = 'processed';
      _backupProgressCompleted = unavailablePcs.length;
      _backupProgressTotal = targets.length;
      _backupStatus = 'Backing up ${targets.length} target(s)…';
      _lastActionStatus = 'Backup: $_backupStatus';
    });
    var saved = 0;
    var skipped = 0;
    var completed = unavailablePcs.length;
    final availableTargets = targets
        .where((pc) => !unavailablePcs.contains(pc.toLowerCase()))
        .toList();
    await _runConfigurationWorkers(availableTargets, workers, (pc) async {
      final alreadyExists = existingSet.contains(pc.toLowerCase());
      if (alreadyExists && policy == BackupConflictPolicy.missingPcsOnly) {
        skipped++;
      } else {
        try {
          final result = await service.backup(
            pc,
            root,
            overwrite: alreadyExists,
          );
          if (result.success && result.copiedFiles.isNotEmpty) {
            saved++;
            final hasAudio = audioConfigurationFileNames.every(
              result.copiedFiles.contains,
            );
            final hasDisplay = result.copiedFiles.contains(
              displayConfigurationFileName,
            );
            if (!hasAudio || !hasDisplay) {
              issues.add(
                TargetOperationIssue(
                  pc: pc,
                  severity: TargetOperationIssueSeverity.warning,
                  message: hasAudio
                      ? 'Display configuration was unavailable; only audio configuration was backed up.'
                      : 'A complete audio configuration was unavailable; only display configuration was backed up.',
                ),
              );
            }
          } else if (!result.success) {
            issues.add(
              TargetOperationIssue(
                pc: pc,
                severity: TargetOperationIssueSeverity.error,
                message: normalizeTargetOperationIssue(pc, result.error),
              ),
            );
          }
        } on Object catch (error) {
          issues.add(
            TargetOperationIssue(
              pc: pc,
              severity: TargetOperationIssueSeverity.error,
              message: normalizeTargetOperationIssue(pc, error),
            ),
          );
        }
      }
      completed++;
      if (mounted) {
        setState(() {
          _backupProgressCompleted = completed;
          if (!_configurationStopRequested) {
            _backupStatus = 'Backing up… $completed of ${targets.length}';
            _announceProgress('Backup: $_backupStatus');
          }
        });
      }
    });
    if (!mounted) return;
    final stopped = _configurationStopRequested;
    final failureCount = issues
        .where((issue) => issue.severity == TargetOperationIssueSeverity.error)
        .length;
    final warningCount = issues.length - failureCount;
    setState(() {
      _isBackingUp = false;
      _backupStatus = stopped
          ? 'Backup stopped · $completed of ${targets.length} processed, $saved saved'
          : failureCount > 0
          ? 'Backup finished with issues · $saved saved, $failureCount failed${warningCount == 0 ? '' : ', $warningCount warning${warningCount == 1 ? '' : 's'}'}'
          : warningCount > 0
          ? 'Backup complete with warnings · $saved saved, $warningCount warning${warningCount == 1 ? '' : 's'}'
          : 'Backup complete · $saved saved${skipped == 0 ? '' : ', $skipped skipped'}';
      _lastActionStatus = 'Backup: $_backupStatus';
    });
    if (issues.isNotEmpty) {
      _showGroupedTargetIssues(
        title: stopped
            ? 'Backup stopped with issues'
            : failureCount > 0
            ? 'Backup completed with issues'
            : 'Backup completed with warnings',
        summary:
            '$saved of ${targets.length} target(s) backed up. '
            '$failureCount target(s) failed and $warningCount completed with warnings.'
            '${skipped == 0 ? '' : ' $skipped target(s) were skipped.'}',
        issues: issues,
      );
    } else if (!stopped) {
      _showSuccessMessage('Backups saved to $root.');
    }
  }

  Future<void> _startRestoreConfig({List<String>? targetsOverride}) async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return;
    }
    final targets = targetsOverride ?? await _resolveOperationTargets();
    if (targets == null || targets.isEmpty || !mounted) return;
    await _restoreTargets(targets, onlyMissing: false, useLatest: false);
  }

  Future<void> _restoreAllMissingFromBackups() async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return;
    }
    final includedFilesByPc = <String, Set<String>>{
      for (final result in _monitorResults)
        if (missingConfigurationFilesForRestore(result).isNotEmpty)
          result.pc: missingConfigurationFilesForRestore(result),
    };
    final targets = includedFilesByPc.keys.toList();
    if (targets.isEmpty) {
      _showActionNeededMessage(
        'No scanned PCs are missing local configurations.',
      );
      return;
    }
    final proceed = await _confirmHardwareRestoreWarning();
    if (proceed != true || !mounted) return;
    await _restoreTargets(
      targets,
      onlyMissing: true,
      useLatest: true,
      includedFilesByPc: includedFilesByPc,
    );
  }

  Future<bool?> _confirmHardwareRestoreWarning() {
    return showDialog<bool>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.warning_amber_rounded),
            SizedBox(width: 10),
            Expanded(child: Text('Hardware may have changed')),
          ],
        ),
        content: const SizedBox(
          width: 500,
          child: Text(configurationHardwareRestoreWarning),
        ),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: const Text('Cancel operation'),
          ),
          FilledButton(
            key: const Key('proceedWithHardwareWarningButton'),
            onPressed: () => Navigator.of(dialogContext).pop(true),
            child: const Text('Continue restore'),
          ),
        ],
      ),
    );
  }

  Future<RestoreConflictPolicy?> _chooseBatchRestoreConflictPolicy(
    int localConfigurationCount,
  ) {
    return showDialog<RestoreConflictPolicy>(
      context: context,
      barrierDismissible: false,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.warning_amber_rounded),
            SizedBox(width: 10),
            Expanded(child: Text('Existing local configurations found')),
          ],
        ),
        content: SizedBox(
          width: 540,
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Text(
                '$localConfigurationCount selected PCs already have one or more local configuration files. '
                'Choose one restore mode for the entire group. Both options use each PC’s latest backup.',
              ),
              const SizedBox(height: 12),
              const Text(configurationHardwareRestoreWarning),
            ],
          ),
        ),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('Cancel operation'),
          ),
          OutlinedButton(
            key: const Key('restoreOnlyMissingConfigsButton'),
            onPressed: () =>
                Navigator.of(dialogContext)
                    .pop(RestoreConflictPolicy.restoreOnlyMissing),
            child: const Text('Restore only missing configs'),
          ),
          FilledButton(
            key: const Key('restoreOverwriteAllLatestButton'),
            onPressed: () =>
                Navigator.of(dialogContext)
                    .pop(RestoreConflictPolicy.overwriteAllWithLatest),
            child: const Text('Overwrite all local with latest backup'),
          ),
        ],
      ),
    );
  }

  Future<void> _restoreTargets(
    List<String> targets, {
    required bool onlyMissing,
    required bool useLatest,
    Map<String, Set<String>>? includedFilesByPc,
  }) async {
    final workers = int.tryParse(_workersController.text.trim());
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return;
    }
    final root = _backupFolderController.text.trim();
    if (root.isEmpty) {
      _showActionNeededMessage('Choose a backup folder in Settings first.');
      return;
    }
    final repository = const ConfigurationBackupRepository();
    final service = ConfigurationBackupService(
      projectRoot: _projectRootController.text.trim(),
      historyRoot: _deploymentHistoryRoot,
    );
    setState(() {
      _isRestoring = true;
      _configurationStopRequested = false;
      _configurationProgressVerb = 'checked';
      _restoreProgressCompleted = 0;
      _restoreProgressTotal = targets.length;
      _restoreStatus = 'Preparing restore for ${targets.length} target(s)…';
      _lastActionStatus = 'Restore: $_restoreStatus';
    });
    var restored = 0;
    var skippedWithoutBackups = 0;
    var skippedExisting = 0;
    final failures = <String>[];
    var cancelled = false;
    RestoreConflictPolicy? batchConflictPolicy;
    final preparations = <String, _RestorePreparation>{};
    var checked = 0;

    await _runConfigurationWorkers(targets, workers, (pc) async {
      try {
        final versions = await repository.versions(root, pc);
        if (versions.isEmpty) {
          skippedWithoutBackups++;
        } else if (!await service.canReachTarget(pc)) {
          failures.add('$pc: Target is offline or SMB is unavailable.');
        } else {
          preparations[pc] = _RestorePreparation(
            versions: versions,
            targetState: await service.inspectTarget(pc),
          );
        }
      } on Object catch (error) {
        failures.add('$pc: $error');
      }
      checked++;
      if (mounted) {
        setState(() {
          _restoreProgressCompleted = checked;
          if (!_configurationStopRequested) {
            _restoreStatus = 'Preparing restore… $checked of ${targets.length}';
            _announceProgress('Restore: $_restoreStatus');
          }
        });
      }
    });
    if (!mounted) return;
    if (_configurationStopRequested) {
      setState(() {
        _isRestoring = false;
        _restoreStatus =
            'Restore stopped · $checked of ${targets.length} checked';
        _lastActionStatus = 'Restore: $_restoreStatus';
      });
      return;
    }

    final localConfigurationCount = preparations.values
        .where((preparation) => preparation.targetState.hasAny)
        .length;
    if (shouldOfferBatchRestoreModes(
      selectedTargetCount: targets.length,
      localConfigurationTargetCount: localConfigurationCount,
      onlyMissing: onlyMissing,
    )) {
      batchConflictPolicy = await _chooseBatchRestoreConflictPolicy(
        localConfigurationCount,
      );
      if (batchConflictPolicy == null) cancelled = true;
    }

    var completed = skippedWithoutBackups + failures.length;
    final pending =
        <
          ({
            String pc,
            BackupVersion version,
            Set<String>? includedFiles,
            bool onlyMissing,
          })
        >[];
    setState(() {
      _configurationProgressVerb = 'processed';
      _restoreProgressCompleted = completed;
      _restoreStatus = 'Selecting backups to restore…';
      _lastActionStatus = 'Restore: $_restoreStatus';
    });

    for (final pc in targets) {
      final preparation = preparations[pc];
      if (preparation == null) continue;
      if (cancelled || _configurationStopRequested) break;
      try {
        var version = preparation.versions.first;
        final targetState = preparation.targetState;
        final restoreOnlyMissing =
            onlyMissing ||
            batchConflictPolicy == RestoreConflictPolicy.restoreOnlyMissing;
        if (restoreOnlyMissing && targetState.hasAll) {
          skippedExisting++;
          completed++;
          if (mounted) {
            setState(() {
              _restoreProgressCompleted = completed;
              _restoreStatus = 'Restoring… $completed of ${targets.length}';
              _announceProgress('Restore: $_restoreStatus');
            });
          }
          continue;
        }
        if (!useLatest && batchConflictPolicy == null) {
          final selected = await _chooseRestoreVersion(
            pc,
            preparation.versions,
            targetState,
            service,
          );
          if (selected == null) {
            cancelled = true;
            break;
          }
          version = selected;
        }

        pending.add((
          pc: pc,
          version: version,
          includedFiles: includedFilesByPc?[pc],
          onlyMissing: restoreOnlyMissing && includedFilesByPc?[pc] == null,
        ));
      } on Object catch (error) {
        failures.add('$pc: $error');
        completed++;
      }
      if (mounted) {
        setState(() {
          _restoreProgressCompleted = completed;
          _restoreStatus =
              'Selecting backups… ${pending.length} of ${preparations.length} ready';
          _lastActionStatus = 'Restore: $_restoreStatus';
        });
      }
    }

    if (!cancelled && !_configurationStopRequested) {
      setState(() {
        _restoreStatus = 'Restoring ${pending.length} target(s)…';
        _lastActionStatus = 'Restore: $_restoreStatus';
      });
      final pendingByPc = {for (final item in pending) item.pc: item};
      await _runConfigurationWorkers(
        pending.map((item) => item.pc).toList(),
        workers,
        (pc) async {
          final item = pendingByPc[pc]!;
          try {
            final result = await service.restore(
              pc,
              item.version,
              onlyMissing: item.onlyMissing,
              includedFiles: item.includedFiles,
            );
            if (result.success) {
              restored++;
            } else {
              failures.add('$pc: ${result.error}');
            }
          } on Object catch (error) {
            failures.add('$pc: $error');
          }
          completed++;
          if (mounted) {
            setState(() {
              _restoreProgressCompleted = completed;
              if (!_configurationStopRequested) {
                _restoreStatus = 'Restoring… $completed of ${targets.length}';
                _announceProgress('Restore: $_restoreStatus');
              }
            });
          }
        },
      );
    }
    if (!mounted) return;
    final stopped = _configurationStopRequested;
    final restoredOnlyMissing =
        onlyMissing ||
        batchConflictPolicy == RestoreConflictPolicy.restoreOnlyMissing;
    final usedLatestBackups = useLatest || batchConflictPolicy != null;
    setState(() {
      _isRestoring = false;
      _restoreStatus = stopped
          ? 'Restore stopped · $completed of ${targets.length} processed, $restored restored'
          : cancelled
          ? 'Restore cancelled · $restored restored'
          : failures.isNotEmpty
          ? 'Restore finished with issues · $restored restored, ${failures.length} failed'
          : 'Restore complete · $restored restored${skippedExisting == 0 ? '' : ', $skippedExisting without missing configs skipped'}${skippedWithoutBackups == 0 ? '' : ', $skippedWithoutBackups without backups'}';
      _lastActionStatus = 'Restore: $_restoreStatus';
    });
    if (failures.isNotEmpty) {
      _showErrorMessage('Some restores failed:\n\n${failures.join('\n')}');
    } else if (!cancelled && !stopped) {
      _showSuccessMessage(
        restoredOnlyMissing
            ? '$restored PC(s) had missing configurations restored from their latest backups.'
                  '${skippedExisting == 0 ? '' : ' $skippedExisting PC(s) had no missing configurations.'}'
            : '$restored PC(s) restored from ${usedLatestBackups ? 'their latest backups' : 'the selected backups'}.',
      );
    }
  }

  Future<BackupVersion?> _chooseRestoreVersion(
    String pc,
    List<BackupVersion> versions,
    TargetConfigurationState target,
    ConfigurationBackupService service,
  ) async {
    final repository = const ConfigurationBackupRepository();
    var selected = versions.first;
    var selectedBackupDates = await repository.fileModifiedDates(
      selected.folder,
    );
    var identicalFiles = await service.filesIdentical(pc, selected);
    if (!mounted) return null;
    var checkingSelection = false;
    return showDialog<BackupVersion>(
      context: context,
      barrierDismissible: false,
      builder: (dialogContext) => StatefulBuilder(
        builder: (context, setDialogState) {
          final comparison = _configurationFileComparisons(
            target.modifiedAt,
            selectedBackupDates,
            identicalFiles,
          );
          return AlertDialog(
            title: Row(
              children: [
                Icon(
                  target.hasAny
                      ? Icons.warning_amber_rounded
                      : Icons.settings_backup_restore_rounded,
                ),
                const SizedBox(width: 10),
                Expanded(child: Text('Restore config · $pc')),
              ],
            ),
            content: SizedBox(
              width: 540,
              child: Column(
                mainAxisSize: MainAxisSize.min,
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Text(
                    target.hasAny
                        ? 'This PC already has local configuration files. Restoring will overwrite its local files.\n\n${checkingSelection ? 'Checking selected backup…' : comparison}'
                        : 'This PC has no local configuration files.',
                  ),
                  const SizedBox(height: 12),
                  Container(
                    padding: const EdgeInsets.all(12),
                    decoration: BoxDecoration(
                      color: Theme.of(context).colorScheme.tertiaryContainer
                          .withValues(alpha: 0.55),
                      borderRadius: BorderRadius.circular(10),
                    ),
                    child: const Row(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                        Icon(Icons.warning_amber_rounded, size: 20),
                        SizedBox(width: 8),
                        Expanded(
                          child: Text(configurationHardwareRestoreWarning),
                        ),
                      ],
                    ),
                  ),
                  const SizedBox(height: 16),
                  DropdownButtonFormField<BackupVersion>(
                    key: Key('restoreVersion-$pc'),
                    initialValue: selected,
                    decoration: const InputDecoration(
                      labelText: 'Backup version',
                    ),
                    items: [
                      for (final version in versions)
                        DropdownMenuItem(
                          value: version,
                          child: Text(version.label),
                        ),
                    ],
                    onChanged: checkingSelection
                        ? null
                        : (value) async {
                            if (value != null) {
                              setDialogState(() {
                                selected = value;
                                checkingSelection = true;
                              });
                              final dates = await repository.fileModifiedDates(
                                value.folder,
                              );
                              final matches = await service.filesIdentical(
                                pc,
                                value,
                              );
                              if (!dialogContext.mounted) return;
                              setDialogState(() {
                                selectedBackupDates = dates;
                                identicalFiles = matches;
                                checkingSelection = false;
                              });
                            }
                          },
                  ),
                ],
              ),
            ),
            actions: [
              TextButton(
                onPressed: () => Navigator.of(dialogContext).pop(),
                child: const Text('Cancel operation'),
              ),
              FilledButton(
                key: Key('confirmRestore-$pc'),
                onPressed: checkingSelection
                    ? null
                    : () => Navigator.of(dialogContext).pop(selected),
                child: Text(
                  target.hasAny ? 'Overwrite local config' : 'Restore',
                ),
              ),
            ],
          );
        },
      ),
    );
  }

  String _configurationFileComparisons(
    Map<String, DateTime> localDates,
    Map<String, DateTime> backupDates,
    Map<String, bool> identicalFiles,
  ) {
    return configurationFileNames
        .map((name) {
          final local = localDates[name];
          final backup = backupDates[name];
          if (local == null && backup == null) {
            return '• $name: unavailable in both';
          }
          if (local == null) {
            return '• $name: backup copy will restore a missing file';
          }
          if (backup == null) {
            return '• $name: only the local copy is available';
          }
          final localTime = _formatDateTime(local);
          final backupTime = _formatDateTime(backup);
          if (local.isAfter(backup)) {
            return '• $name: local is newer ($localTime vs $backupTime)';
          }
          if (backup.isAfter(local)) {
            return '• $name: backup is newer ($backupTime vs $localTime)';
          }
          return identicalFiles[name] == true
              ? '• $name: files are identical ($localTime)'
              : '• $name: modified times match, but contents differ ($localTime)';
        })
        .join('\n');
  }

  String _formatDateTime(DateTime value) {
    final local = value.toLocal();
    return '${local.year.toString().padLeft(4, '0')}-'
        '${local.month.toString().padLeft(2, '0')}-'
        '${local.day.toString().padLeft(2, '0')} '
        '${local.hour.toString().padLeft(2, '0')}:'
        '${local.minute.toString().padLeft(2, '0')}';
  }

  Directory _bgInfoDirectory(String value) {
    final directory = Directory(value);
    if (directory.isAbsolute) return directory;
    return Directory(
      _join(_join(_projectRootController.text.trim(), 'BGInfo'), value),
    );
  }

  Future<void> _openBgInfoDownload() async {
    try {
      await widget.webUrlLauncher(bgInfoDownloadUrl);
    } catch (error) {
      if (!mounted) return;
      ScaffoldMessenger.of(context).showSnackBar(
        SnackBar(content: Text('Could not open the BGInfo download: $error')),
      );
    }
  }

  Future<void> _showBgInfoFolderDialog({
    bool enableAfterSelection = false,
  }) async {
    final selected = await showDialog<bool>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.info_outline),
            SizedBox(width: 10),
            Text('BGInfo folder'),
          ],
        ),
        content: const SelectableText(bgInfoFolderHelp),
        actions: [
          TextButton.icon(
            key: const Key('bgInfoFolderDownloadButton'),
            onPressed: _openBgInfoDownload,
            icon: const Icon(Icons.download),
            label: const Text('Download BGInfo64.exe'),
          ),
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: const Text('Cancel'),
          ),
          FilledButton.icon(
            key: const Key('bgInfoModalSelectButton'),
            onPressed: () async {
              final didSelect = await _selectBgInfoFolder();
              if (didSelect && dialogContext.mounted) {
                Navigator.of(dialogContext).pop(true);
              }
            },
            icon: const Icon(Icons.folder_open),
            label: const Text('Select folder'),
          ),
        ],
      ),
    );
    if (enableAfterSelection && selected == true && mounted) {
      _enableBgInfo();
    }
  }

  /// BGInfo and Wallpaper Overlay both set the wallpaper, so enabling one
  /// turns the other off.
  void _enableBgInfo() {
    final replaced = _wallpaperOverlayInstall;
    setState(() {
      _bgInfoInstall = true;
      _wallpaperOverlayInstall = false;
    });
    _scheduleSettingsSave();
    if (replaced) {
      _showActionNeededMessage(
        'Wallpaper Overlay was turned off because BGInfo is now enabled. '
        'Only one can set the wallpaper.',
      );
    }
  }

  void _enableWallpaperOverlay() {
    final replaced = _bgInfoInstall;
    setState(() {
      _wallpaperOverlayInstall = true;
      _bgInfoInstall = false;
    });
    _scheduleSettingsSave();
    if (replaced) {
      _showActionNeededMessage(
        'BGInfo was turned off because Wallpaper Overlay is now enabled. '
        'Deploying removes BGInfo from the target computers.',
      );
    }
  }

  Future<void> _showBgInfoAssetErrorDialog(BgInfoFolderValidation validation) {
    return showDialog<void>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.error_outline),
            SizedBox(width: 10),
            Text('BGInfo folder needs attention'),
          ],
        ),
        content: SizedBox(
          width: 480,
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              const Text(
                'BGInfo remains disabled until this folder has exactly one of each required asset:',
              ),
              const SizedBox(height: 12),
              SelectableText(
                validation.errors.map((error) => '• $error').join('\n'),
              ),
              const SizedBox(height: 12),
              const Text('Fix the listed files, then select the folder again.'),
            ],
          ),
        ),
        actions: [
          TextButton.icon(
            key: const Key('bgInfoAssetErrorDownloadButton'),
            onPressed: _openBgInfoDownload,
            icon: const Icon(Icons.download),
            label: const Text('Download BGInfo64.exe'),
          ),
          FilledButton(
            key: const Key('bgInfoAssetErrorCloseButton'),
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('OK'),
          ),
        ],
      ),
    );
  }

  Future<bool> _validateCurrentBgInfoFolder() async {
    final folderPath = _bgInfoFolderController.text.trim();
    if (folderPath.isEmpty) return false;
    final folder = _bgInfoDirectory(folderPath);
    final validation = await widget.bgInfoAssetValidator(folder);
    if (validation.isValid) return true;
    if (mounted) await _showBgInfoAssetErrorDialog(validation);
    return false;
  }

  Future<void> _setBgInfoInstall(bool value) async {
    if (!value) {
      setState(() => _bgInfoInstall = false);
      _scheduleSettingsSave();
      return;
    }
    if (_bgInfoFolderController.text.trim().isEmpty) {
      await _showBgInfoFolderDialog(enableAfterSelection: true);
      return;
    }
    if (!await _validateCurrentBgInfoFolder()) return;
    _enableBgInfo();
  }

  Directory _wallpaperOverlayDirectory(String value) {
    final directory = Directory(value);
    if (directory.isAbsolute) return directory;
    return Directory(
      _join(
        _join(_projectRootController.text.trim(), 'WallpaperOverlay'),
        value,
      ),
    );
  }

  Future<bool> _selectWallpaperOverlayFolder() async {
    final overlayRoot = Directory(
      _join(_projectRootController.text.trim(), 'WallpaperOverlay'),
    ).absolute;
    final currentValue = _wallpaperOverlayFolderController.text.trim();
    final initialDirectory = currentValue.isEmpty
        ? overlayRoot.path
        : _wallpaperOverlayDirectory(currentValue).absolute.path;
    final selectedPath = await widget.directoryPicker(initialDirectory);
    if (selectedPath == null || selectedPath.trim().isEmpty || !mounted) {
      return false;
    }

    final selected = Directory(selectedPath).absolute;
    final validation = await widget.wallpaperOverlayValidator(selected);
    if (!validation.isValid) {
      if (mounted) await _showWallpaperOverlayErrorDialog(validation);
      return false;
    }
    setState(() => _wallpaperOverlayFolderController.text = selected.path);
    _scheduleSettingsSave();
    return true;
  }

  Future<void> _openWallpaperDesigner() async {
    final currentValue = _wallpaperOverlayFolderController.text.trim();
    final projectRoot = _projectRootController.text.trim();
    final savedFolder = await showWallpaperDesigner(
      context,
      projectRoot: projectRoot,
      initialFolder: currentValue.isEmpty
          ? null
          : _wallpaperOverlayDirectory(currentValue).absolute.path,
      defaultParent: Directory(_join(projectRoot, 'WallpaperOverlay'))
          .absolute
          .path,
      directoryPicker: widget.designerDirectoryPicker,
      imagePicker: widget.imagePicker,
      rendererFactory: widget.wallpaperRendererFactory,
    );
    if (savedFolder == null || !mounted) return;
    setState(() => _wallpaperOverlayFolderController.text = savedFolder);
    _scheduleSettingsSave();
  }

  Future<void> _showWallpaperOverlayFolderDialog({
    bool enableAfterSelection = false,
  }) async {
    final selected = await showDialog<bool>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.info_outline),
            SizedBox(width: 10),
            Flexible(child: Text('Wallpaper overlay folder')),
          ],
        ),
        content: const SelectableText(wallpaperOverlayFolderHelp),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: const Text('Cancel'),
          ),
          TextButton.icon(
            key: const Key('wallpaperOverlayModalDesignerButton'),
            onPressed: () {
              Navigator.of(dialogContext).pop(false);
              unawaited(_openWallpaperDesigner());
            },
            icon: const Icon(Icons.design_services_outlined),
            label: const Text('Open designer'),
          ),
          FilledButton.icon(
            key: const Key('wallpaperOverlayModalSelectButton'),
            onPressed: () async {
              final didSelect = await _selectWallpaperOverlayFolder();
              if (didSelect && dialogContext.mounted) {
                Navigator.of(dialogContext).pop(true);
              }
            },
            icon: const Icon(Icons.folder_open),
            label: const Text('Select folder'),
          ),
        ],
      ),
    );
    if (enableAfterSelection && selected == true && mounted) {
      _enableWallpaperOverlay();
    }
  }

  Future<void> _showWallpaperOverlayErrorDialog(
    WallpaperOverlayFolderValidation validation,
  ) {
    return showDialog<void>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Row(
          children: [
            Icon(Icons.error_outline),
            SizedBox(width: 10),
            Flexible(child: Text('Wallpaper overlay folder needs attention')),
          ],
        ),
        content: SizedBox(
          width: 480,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                const Text(
                  'Wallpaper Overlay remains disabled until this folder has a valid layout:',
                ),
                const SizedBox(height: 12),
                SelectableText(
                  validation.errors.map((error) => '• $error').join('\n'),
                ),
                const SizedBox(height: 12),
                const Text(
                  'Fix the layout in the Wallpaper designer, then select the folder again.',
                ),
              ],
            ),
          ),
        ),
        actions: [
          TextButton.icon(
            key: const Key('wallpaperOverlayErrorDesignerButton'),
            onPressed: () {
              Navigator.of(dialogContext).pop();
              unawaited(_openWallpaperDesigner());
            },
            icon: const Icon(Icons.design_services_outlined),
            label: const Text('Open designer'),
          ),
          FilledButton(
            key: const Key('wallpaperOverlayErrorCloseButton'),
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('OK'),
          ),
        ],
      ),
    );
  }

  Future<bool> _validateCurrentWallpaperOverlayFolder() async {
    final folderPath = _wallpaperOverlayFolderController.text.trim();
    if (folderPath.isEmpty) return false;
    final folder = _wallpaperOverlayDirectory(folderPath);
    final validation = await widget.wallpaperOverlayValidator(folder);
    if (validation.isValid) return true;
    if (mounted) await _showWallpaperOverlayErrorDialog(validation);
    return false;
  }

  Future<void> _setWallpaperOverlayInstall(bool value) async {
    if (!value) {
      setState(() => _wallpaperOverlayInstall = false);
      _scheduleSettingsSave();
      return;
    }
    if (_wallpaperOverlayFolderController.text.trim().isEmpty) {
      await _showWallpaperOverlayFolderDialog(enableAfterSelection: true);
      return;
    }
    if (!await _validateCurrentWallpaperOverlayFolder()) return;
    _enableWallpaperOverlay();
  }

  Future<void> _loadTargetsFile({bool silent = false}) async {
    final targetsFile = _selectedTargetsFile;
    setState(() => _isUpdatingTargetsFile = true);
    try {
      final contents = await widget.targetFileLoader(targetsFile.path);
      if (!mounted) return;
      setState(() => _targetsFileController.text = contents);
      final validation = validateTargetFileContents(contents);
      if (!validation.isValid && !silent) {
        await _showTargetFileDialog(
          errors: validation.errors,
          path: targetsFile.path,
        );
      } else if (!silent) {
        _showSuccessMessage('Loaded ${targetsFile.path}.');
      }
    } on FileSystemException catch (error) {
      if (!silent) {
        await _showTargetFileDialog(
          errors: ['The file could not be read: ${error.message}'],
          path: targetsFile.path,
        );
      }
    } on FormatException {
      if (!silent) {
        await _showTargetFileDialog(
          errors: const ['Save the file as UTF-8 plain text and try again.'],
          path: targetsFile.path,
        );
      }
    } finally {
      if (mounted) setState(() => _isUpdatingTargetsFile = false);
    }
  }

  Future<void> _saveTargetsFile() async {
    FocusManager.instance.primaryFocus?.unfocus();
    final validation = validateTargetFileContents(_targetsFileController.text);
    if (!validation.isValid) {
      await _showTargetFileDialog(
        errors: validation.errors,
        path: _selectedTargetsFile.path,
      );
      return;
    }
    final targetsFile = _selectedTargetsFile;
    setState(() => _isUpdatingTargetsFile = true);
    try {
      await targetsFile.writeAsString(_targetsFileController.text);
      if (!mounted) return;
      _showSuccessMessage('Saved ${targetsFile.path}.');
    } on FileSystemException catch (error) {
      if (!mounted) return;
      _showErrorMessage('Could not save target file: ${error.message}');
    } finally {
      if (mounted) setState(() => _isUpdatingTargetsFile = false);
    }
  }

  File get _selectedTargetsFile {
    final path = _targetsFilePathController.text.trim();
    return File(
      path.isEmpty
          ? _join(_projectRootController.text.trim(), 'targets.txt')
          : path,
    );
  }

  Future<void> _selectTargetsFile() async {
    final currentFile = _selectedTargetsFile.absolute;
    final initialDirectory = currentFile.parent.existsSync()
        ? currentFile.parent.path
        : _projectRootController.text.trim();
    final selectedPath = await widget.targetFilePicker(initialDirectory);
    if (selectedPath == null || selectedPath.trim().isEmpty || !mounted) return;

    final file = File(selectedPath).absolute;
    try {
      final contents = await widget.targetFileLoader(file.path);
      final validation = validateTargetFileContents(contents);
      if (!validation.isValid) {
        await _showTargetFileDialog(errors: validation.errors, path: file.path);
        return;
      }
      if (!mounted) return;
      setState(() {
        _targetsFilePathController.text = file.path;
        _targetsFileController.text = contents;
        _targetSource = TargetSource.file;
      });
      _scheduleSettingsSave();
    } on FileSystemException catch (error) {
      if (mounted) {
        await _showTargetFileDialog(
          errors: ['The file could not be read: ${error.message}'],
          path: file.path,
        );
      }
    } on FormatException {
      if (mounted) {
        await _showTargetFileDialog(
          errors: const ['Save the file as UTF-8 plain text and try again.'],
          path: file.path,
        );
      }
    }
  }

  Future<List<String>?> _loadValidatedTargets() async {
    final file = _selectedTargetsFile;
    try {
      final contents = await widget.targetFileLoader(file.path);
      final validation = validateTargetFileContents(contents);
      if (!validation.isValid) {
        await _showTargetFileDialog(errors: validation.errors, path: file.path);
        return null;
      }
      return validation.targets;
    } on FileSystemException catch (error) {
      await _showTargetFileDialog(
        errors: ['The file could not be read: ${error.message}'],
        path: file.path,
      );
      return null;
    } on FormatException {
      await _showTargetFileDialog(
        errors: const ['Save the file as UTF-8 plain text and try again.'],
        path: file.path,
      );
      return null;
    }
  }

  Future<void> _showTargetFileDialog({
    List<String> errors = const [],
    String? path,
  }) {
    return showDialog<void>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Row(
          children: [
            Icon(errors.isEmpty ? Icons.help_outline : Icons.error_outline),
            const SizedBox(width: 10),
            Text(
              errors.isEmpty
                  ? 'Target file format'
                  : 'Target file needs attention',
            ),
          ],
        ),
        content: SizedBox(
          width: 520,
          child: SingleChildScrollView(
            child: Column(
              mainAxisSize: MainAxisSize.min,
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                if (path != null) ...[
                  SelectableText(path),
                  const SizedBox(height: 12),
                ],
                if (errors.isNotEmpty) ...[
                  SelectableText(
                    errors.map((error) => '• $error').join('\n'),
                    key: const Key('targetFileValidationErrors'),
                  ),
                  const SizedBox(height: 16),
                ],
                const SelectableText(targetFileHelp),
              ],
            ),
          ),
        ),
        actions: [
          FilledButton(
            key: const Key('targetFileDialogCloseButton'),
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('OK'),
          ),
        ],
      ),
    );
  }

  List<String> _directTargets() {
    return _parseTargetText(_targetsController.text);
  }

  List<String> _parseTargetText(String contents) {
    return contents
        .split(RegExp(r'[\r\n,;]+'))
        .map((target) => target.trim())
        .where((target) => target.isNotEmpty && !target.startsWith('#'))
        .toSet()
        .toList();
  }

  Future<void> _loadDetailedLogFile({bool showErrors = true}) async {
    final path = _detailedLogPath;
    if (path == null || path.isEmpty) return;
    try {
      final contents = await File(path).readAsString();
      if (!mounted) return;
      // Replace rather than append: the in-app log already holds the same
      // lines the orchestrator wrote to the file.
      _log.replaceAll([
        ...const LineSplitter().convert(contents.trimRight()),
        for (final entry in _scriptResultsByPc.entries)
          ..._scriptStatusLines(entry.key, entry.value),
      ]);
      _flushUiNow();
    } on FileSystemException catch (error) {
      if (!mounted) return;
      if (showErrors) {
        _showErrorMessage('Could not open detailed log: ${error.message}');
      }
    }
  }

  Future<void> _showDetailedLogModal({String? initialPc}) async {
    // Only fall back to the file when nothing is in memory, for example after
    // the in-app log was cleared. Otherwise the file would duplicate it.
    if (_detailedLogPath != null && _log.isEmpty) {
      await _loadDetailedLogFile(showErrors: false);
    }
    if (!mounted) return;
    var selectedPc = initialPc;
    // Filtering runs only when the log or the selected PC changes, not on
    // every rebuild of the dialog.
    var cachedVersion = -1;
    String? cachedPc;
    var filteredLines = const <String>[];
    var followTail = true;
    await showDialog<void>(
      context: context,
      builder: (dialogContext) => StatefulBuilder(
        builder: (dialogContext, setDialogState) {
          final selectedScriptResults = selectedPc == null
              ? const <ScriptDeploymentResult>[]
              : completeScriptStatusList(
                  _scriptResultsByPc[selectedPc] ??
                      const <ScriptDeploymentResult>[],
                );
          return AlertDialog(
            title: const Row(
              children: [
                Icon(Icons.article_outlined),
                SizedBox(width: 10),
                Text('Detailed log'),
              ],
            ),
            content: SizedBox(
              width: 940,
              height: (MediaQuery.sizeOf(dialogContext).height - 180).clamp(
                300,
                700,
              ),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Autocomplete<String>(
                    initialValue: TextEditingValue(text: initialPc ?? ''),
                    displayStringForOption: (pc) => pc,
                    optionsBuilder: (value) =>
                        filterPcChoices(_knownTargets, value.text),
                    onSelected: (pc) {
                      setDialogState(() => selectedPc = pc);
                    },
                    fieldViewBuilder:
                        (context, controller, focusNode, onFieldSubmitted) {
                          return TextField(
                            key: const Key('detailedLogSearchField'),
                            controller: controller,
                            focusNode: focusNode,
                            autofocus: initialPc == null,
                            decoration: InputDecoration(
                              labelText: 'Filter by PC',
                              hintText: 'Start typing a PC name',
                              prefixIcon: const Icon(Icons.search),
                              suffixIcon: selectedPc == null
                                  ? null
                                  : IconButton(
                                      tooltip: 'Show all PCs',
                                      onPressed: () {
                                        controller.clear();
                                        setDialogState(() => selectedPc = null);
                                        focusNode.requestFocus();
                                      },
                                      icon: const Icon(Icons.clear),
                                    ),
                              border: const OutlineInputBorder(),
                              isDense: true,
                            ),
                            onChanged: (_) {
                              if (selectedPc != null) {
                                setDialogState(() => selectedPc = null);
                              }
                            },
                          );
                        },
                  ),
                  const SizedBox(height: 12),
                  Container(
                    key: const Key('scriptStatusPanel'),
                    padding: const EdgeInsets.all(12),
                    decoration: BoxDecoration(
                      color: Theme.of(dialogContext)
                          .colorScheme
                          .surfaceContainerHighest,
                      borderRadius: BorderRadius.circular(8),
                      border: Border.all(
                        color: Theme.of(dialogContext)
                            .colorScheme
                            .outlineVariant,
                      ),
                    ),
                    child: selectedPc == null
                        ? const Row(
                            children: [
                              Icon(Icons.info_outline, size: 20),
                              SizedBox(width: 8),
                              Text('Select a PC to view script statuses.'),
                            ],
                          )
                        : Column(
                            crossAxisAlignment: CrossAxisAlignment.stretch,
                            children: [
                              Text(
                                'Script statuses — $selectedPc',
                                style: Theme.of(dialogContext)
                                    .textTheme
                                    .labelLarge,
                              ),
                              const SizedBox(height: 8),
                              for (final script in selectedScriptResults)
                                Padding(
                                  padding: const EdgeInsets.only(top: 6),
                                  child: Row(
                                    children: [
                                      Icon(
                                        _severityIcon(script.severity),
                                        color: _severityColor(script.severity),
                                        size: 20,
                                      ),
                                      const SizedBox(width: 8),
                                      Expanded(
                                        child: Text(
                                          _scriptDisplayName(script.name),
                                          overflow: TextOverflow.ellipsis,
                                        ),
                                      ),
                                      const SizedBox(width: 12),
                                      Text(
                                        _resultLabel(script.severity),
                                        style: TextStyle(
                                          color: _severityColor(
                                            script.severity,
                                          ),
                                          fontWeight: FontWeight.w600,
                                        ),
                                      ),
                                    ],
                                  ),
                                ),
                            ],
                          ),
                  ),
                  const SizedBox(height: 12),
                  Expanded(
                    child: Container(
                      decoration: BoxDecoration(
                        color: const Color(0xff111827),
                        borderRadius: BorderRadius.circular(8),
                      ),
                      padding: const EdgeInsets.all(12),
                      // Rebuilds when new lines are published, so the dialog
                      // stays live during a run. Lines are built lazily: a
                      // single text block of a large log is slow to lay out
                      // and can exhaust memory.
                      child: ListenableBuilder(
                        listenable: _log,
                        builder: (context, _) {
                          if (cachedVersion != _log.version ||
                              cachedPc != selectedPc) {
                            cachedVersion = _log.version;
                            cachedPc = selectedPc;
                            filteredLines = filterLogLines(
                              _log.lines,
                              selectedPc: selectedPc,
                            );
                            if (followTail) {
                              WidgetsBinding.instance.addPostFrameCallback((_) {
                                if (_outputScrollController.hasClients) {
                                  _outputScrollController.jumpTo(
                                    _outputScrollController
                                        .position
                                        .maxScrollExtent,
                                  );
                                }
                              });
                            }
                          }
                          const logStyle = TextStyle(
                            color: Color(0xffd1d5db),
                            fontFamily: 'monospace',
                            fontSize: 13,
                          );
                          final placeholder = _log.isEmpty
                              ? 'No detailed log output is available.'
                              : filteredLines.isEmpty
                              ? 'No log entries for the selected PC.'
                              : null;
                          final trimmed = _log.trimmedLineCount;
                          return Column(
                            crossAxisAlignment: CrossAxisAlignment.stretch,
                            children: [
                              if (trimmed > 0)
                                Padding(
                                  padding: const EdgeInsets.only(bottom: 8),
                                  child: Text(
                                    'Showing the most recent '
                                    '${_log.length} lines; $trimmed earlier '
                                    'lines are only in the log file'
                                    '${_detailedLogPath == null ? '' : ' (${_detailedLogPath!})'}.',
                                    style: logStyle.copyWith(
                                      color: const Color(0xfffbbf24),
                                    ),
                                  ),
                                ),
                              Expanded(
                                child:
                                    NotificationListener<
                                      UserScrollNotification
                                    >(
                                      onNotification: (notification) {
                                        final position = notification.metrics;
                                        followTail =
                                            position.pixels >=
                                            position.maxScrollExtent - 24;
                                        return false;
                                      },
                                      child: Scrollbar(
                                        controller: _outputScrollController,
                                        thumbVisibility: true,
                                        child: SelectionArea(
                                          child: ListView.builder(
                                            key: const Key('outputText'),
                                            controller: _outputScrollController,
                                            itemCount: placeholder == null
                                                ? filteredLines.length
                                                : 1,
                                            itemBuilder: (context, index) =>
                                                Text.rich(
                                                  TextSpan(
                                                    style: logStyle,
                                                    children: buildSeveritySpans(
                                                      placeholder ??
                                                          filteredLines[index],
                                                    ),
                                                  ),
                                                ),
                                          ),
                                        ),
                                      ),
                                    ),
                              ),
                            ],
                          );
                        },
                      ),
                    ),
                  ),
                ],
              ),
            ),
            actions: [
              if (_detailedLogPath != null)
                IconButton(
                  tooltip: 'Reload detailed log',
                  onPressed: () async {
                    await _loadDetailedLogFile();
                    if (dialogContext.mounted) setDialogState(() {});
                  },
                  icon: const Icon(Icons.refresh),
                ),
              FilledButton(
                onPressed: () => Navigator.of(dialogContext).pop(),
                child: const Text('Close'),
              ),
            ],
          );
        },
      ),
    );
  }

  int _progressRank(PcProgress progress) {
    return switch (progress) {
      PcProgress.queued => 0,
      PcProgress.running => 1,
      PcProgress.complete => 2,
      PcProgress.offline => 3,
      PcProgress.warning => 4,
      PcProgress.error => 5,
      PcProgress.fatal => 6,
    };
  }

  static final RegExp _progressLinePattern = RegExp(
    r'\b(DEBUG|INFO|WARNING|WARN|ERROR|FATAL|CRITICAL)\s+([^:\s]+):\s*(.*)$',
    caseSensitive: false,
  );

  /// Updates per-PC progress from a log line. It changes the maps in place
  /// without rebuilding; [_appendOutput] schedules the rebuild.
  void _updateProgressFromLog(String line) {
    final match = _progressLinePattern.firstMatch(line);
    if (match == null) return;
    final pc = match.group(2)!;
    if (!_pcProgress.containsKey(pc)) return;
    final severity = match.group(1)!.toUpperCase();
    final message = match.group(3)!;
    final next = message.startsWith('Ping test failed')
        ? PcProgress.offline
        : switch (severity) {
            'WARNING' || 'WARN' => PcProgress.warning,
            'ERROR' => PcProgress.error,
            'FATAL' || 'CRITICAL' => PcProgress.fatal,
            _ when message.startsWith('Queuing configuration check') =>
              PcProgress.queued,
            _ when message.startsWith('Deployment complete') =>
              PcProgress.complete,
            _ => PcProgress.running,
          };
    final current = _pcProgress[pc]!;
    final targetFinished = message.startsWith('Deployment complete');
    if (targetFinished) _finishedTargets.add(pc);
    if (_progressRank(next) >= _progressRank(current)) {
      _pcProgress[pc] = next;
    }
  }

  Future<DeploymentReport?> _startDeployment({
    List<String>? targetsOverride,
  }) async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return null;
    }
    FocusManager.instance.primaryFocus?.unfocus();
    final root = _projectRootController.text.trim();
    final workers = int.tryParse(_workersController.text.trim());

    if (!Directory(_join(root, 'installer_scripts')).existsSync()) {
      _showErrorMessage('The installer_scripts folder was not found.');
      return null;
    }
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return null;
    }
    if (_bgInfoInstall) {
      if (_bgInfoFolderController.text.trim().isEmpty) {
        await _showBgInfoFolderDialog();
        return null;
      }
      if (!await _validateCurrentBgInfoFolder()) return null;
    }
    if (_wallpaperOverlayInstall) {
      if (_wallpaperOverlayFolderController.text.trim().isEmpty) {
        await _showWallpaperOverlayFolderDialog();
        return null;
      }
      if (!await _validateCurrentWallpaperOverlayFolder()) return null;
    }

    final deploymentTargets =
        targetsOverride ?? await _resolveOperationTargets();
    if (deploymentTargets == null || !mounted) return null;
    if (deploymentTargets.isEmpty) {
      _showActionNeededMessage('No target PCs were provided.');
      return null;
    }
    setState(() {
      _isRunning = true;
      _status = targetsOverride == null
          ? 'Starting deployment…'
          : 'Starting filtered redeployment…';
      _lastActionStatus = 'Deployment: $_status';
      _detailedLogPath = null;
      _knownTargets = deploymentTargets;
      _pcProgress = {
        for (final target in deploymentTargets) target: PcProgress.queued,
      };
      _finishedTargets = <String>{};
      _scriptResultsByPc = const {};
      _stopRequested = false;
      _deploymentResultsExpanded = true;
    });
    // The log file on disk keeps the full history; the in-app log shows the
    // current run so it doesn't grow for the life of the app.
    _log.clear();
    _log.publish();
    _logTargetSourceNote();

    final orchestrator = NativeOrchestrator(
      projectRoot: root,
      historyRoot: _deploymentHistoryRoot,
      maxWorkers: workers,
      onLog: _appendOutput,
    );
    _deploymentOrchestrator = orchestrator;
    try {
      setState(() {
        _status = targetsOverride == null
            ? 'Deploying ${deploymentTargets.length} target(s)'
            : 'Redeploying ${deploymentTargets.length} selected PC(s)';
        _lastActionStatus = 'Deployment: $_status';
      });
      final report = DeploymentReport.fromJson(
        await orchestrator.deploy(
          deploymentTargets,
          DeploymentOptions(
            audioRecall: _audioRecall,
            displayRecall: _displayRecall,
            bgInfoInstall: _bgInfoInstall,
            desktopShortcuts: _addDesktopShortcuts,
            bgInfoFolder: _bgInfoFolderController.text.trim(),
            wallpaperOverlayInstall: _wallpaperOverlayInstall,
            wallpaperOverlayFolder: _wallpaperOverlayFolderController.text
                .trim(),
          ),
        ),
      );
      if (!mounted) return null;
      _appendReportScriptStatuses(report);
      final reportHasProblems = report.pcs.any((result) => result.hasProblems);
      final operationName = targetsOverride == null
          ? 'Deployment'
          : 'Filtered redeployment';
      setState(() {
        _deploymentOrchestrator = null;
        _isRunning = false;
        _detailedLogPath = report.logFile;
        _knownTargets = report.pcs.map((result) => result.pc).toList();
        _pcProgress = {
          for (final result in report.pcs)
            result.pc: _progressForResult(result),
        };
        _finishedTargets = report.pcs.map((result) => result.pc).toSet();
        _status = _stopRequested
            ? '$operationName stopped'
            : reportHasProblems
            ? '$operationName finished with issues'
            : '$operationName finished successfully';
        _lastActionStatus = 'Deployment: $_status';
      });
      if (targetsOverride != null && !_stopRequested && mounted) {
        final redeployed = report.pcs.map((result) => result.pc).toList();
        ScaffoldMessenger.of(context)
          ..hideCurrentSnackBar()
          ..showSnackBar(
            SnackBar(
              content: Text(
                'Redeployed ${redeployed.length} PC(s). Rescan them to '
                'refresh the scan results.',
              ),
              action: SnackBarAction(
                label: 'Rescan these PCs',
                onPressed: () =>
                    unawaited(_startMonitoring(targetsOverride: redeployed)),
              ),
            ),
          );
      }
      if (!_stopRequested && reportHasProblems) {
        final details = report.pcs
            .where((result) => result.hasProblems)
            .expand(
              (result) => result.issues.isEmpty
                  ? ['${result.pc}: Deployment finished with issues.']
                  : result.issues.map(
                      (issue) =>
                          '${result.pc} · ${issue.component}: ${issue.message}',
                    ),
            )
            .join('\n');
        _showPersistentMessage(
          title: '$operationName issues',
          message: details,
          icon: Icons.warning_amber_rounded,
        );
      }
      return report;
    } on Object catch (error) {
      if (!mounted) return null;
      setState(() {
        _deploymentOrchestrator = null;
        _isRunning = false;
        _status = 'Could not start deployment';
        _lastActionStatus = 'Deployment: $_status';
      });
      _appendOutput('ERROR: $error');
      _showErrorMessage('Deployment could not start.\n\n$error');
      return null;
    }
  }

  Future<DeploymentReport?> _startPostDeploymentRetry({
    required String target,
    required bool refreshDeploymentArea,
    ValueChanged<String>? onProgress,
  }) async {
    final root = _projectRootController.text.trim();
    final workers = int.tryParse(_workersController.text.trim());
    if (!Directory(_join(root, 'installer_scripts')).existsSync()) {
      _showErrorMessage('The installer_scripts folder was not found.');
      return null;
    }
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return null;
    }
    if (_bgInfoInstall) {
      if (_bgInfoFolderController.text.trim().isEmpty) {
        await _showBgInfoFolderDialog();
        return null;
      }
      if (!await _validateCurrentBgInfoFolder()) return null;
    }
    if (_wallpaperOverlayInstall) {
      if (_wallpaperOverlayFolderController.text.trim().isEmpty) {
        await _showWallpaperOverlayFolderDialog();
        return null;
      }
      if (!await _validateCurrentWallpaperOverlayFolder()) return null;
    }

    if (refreshDeploymentArea) {
      setState(() {
        _pcProgress = {..._pcProgress, target: PcProgress.queued};
        _finishedTargets = {..._finishedTargets.where((pc) => pc != target)};
      });
    }

    final orchestrator = NativeOrchestrator(
      projectRoot: root,
      historyRoot: _deploymentHistoryRoot,
      maxWorkers: workers,
      onLog: (line) => _appendOutput(
        line,
        onProgress: onProgress,
        updateProgress: refreshDeploymentArea,
      ),
    );
    try {
      final report = DeploymentReport.fromJson(
        await orchestrator.deploy(
          [target],
          DeploymentOptions(
            audioRecall: _audioRecall,
            displayRecall: _displayRecall,
            bgInfoInstall: _bgInfoInstall,
            desktopShortcuts: _addDesktopShortcuts,
            bgInfoFolder: _bgInfoFolderController.text.trim(),
            wallpaperOverlayInstall: _wallpaperOverlayInstall,
            wallpaperOverlayFolder: _wallpaperOverlayFolderController.text
                .trim(),
          ),
        ),
      );
      if (!mounted) return null;
      _appendReportScriptStatuses(report);
      if (!mounted) return report;
      final targetResult = report.pcs.firstWhere(
        (result) => result.pc == target,
        orElse: () => _failedRetryReport(target).pcs.single,
      );
      setState(() {
        if (report.logFile.isNotEmpty) _detailedLogPath = report.logFile;
        if (refreshDeploymentArea) {
          _pcProgress = {
            ..._pcProgress,
            target: _progressForResult(targetResult),
          };
          _finishedTargets = {..._finishedTargets, target};
        }
      });
      return report;
    } on Object catch (error) {
      _appendOutput('ERROR: $error', onProgress: onProgress);
      if (mounted) {
        _showErrorMessage('Could not retry $target.\n\n$error');
      }
      if (refreshDeploymentArea && mounted) {
        final failedResult = _failedRetryReport(target).pcs.single;
        setState(() {
          _pcProgress = {
            ..._pcProgress,
            target: _progressForResult(failedResult),
          };
          _finishedTargets = {..._finishedTargets, target};
        });
      }
      return null;
    }
  }

  /// Monitors the configured targets, or with [targetsOverride] re-monitors
  /// just those PCs and merges their results into the existing report.
  Future<void> _startMonitoring({List<String>? targetsOverride}) async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return;
    }
    FocusManager.instance.primaryFocus?.unfocus();
    final root = _projectRootController.text.trim();
    final workers = int.tryParse(_workersController.text.trim());

    if (!File(_join(root, 'utility_scripts\\MonitorTarget.ps1')).existsSync()) {
      _showErrorMessage('utility_scripts\\MonitorTarget.ps1 was not found.');
      return;
    }
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return;
    }

    final targets = targetsOverride ?? await _resolveOperationTargets();
    if (targets == null || !mounted) return;
    if (targets.isEmpty) {
      _showActionNeededMessage('No target PCs were provided.');
      return;
    }
    final isPartial = targetsOverride != null;
    final pins = await readPinnedModuleVersions(root);
    if (!mounted) return;
    setState(() {
      _isMonitoring = true;
      _monitorStatus = isPartial
          ? 'Rescanning ${targets.length} selected PC(s)…'
          : 'Scanning ${targets.length} target(s)…';
      _lastActionStatus = 'Scan: $_monitorStatus';
      _monitorTargets = targets;
      _monitorCompletedTargets = <String>{};
      _setPinnedModules(pins);
      // A partial run keeps the report, filter and searches so the user sees
      // the refreshed PCs in place.
      if (!isPartial) {
        _monitorResults = const [];
        _monitorFilter = MonitoringFilter.all;
        _monitoringResultsExpanded = true;
      }
      _monitorStopRequested = false;
    });

    final orchestrator = NativeOrchestrator(
      projectRoot: root,
      historyRoot: _deploymentHistoryRoot,
      maxWorkers: workers,
      onMonitoringProgress: (pc) {
        if (!mounted) return;
        // The progress text reads this set; rebuild on the batch timer.
        _monitorCompletedTargets.add(pc);
        _scheduleUiFlush();
      },
    );
    _monitoringOrchestrator = orchestrator;
    try {
      final report = MonitoringReport.fromJson(
        await orchestrator.monitor(targets),
      );
      if (!mounted) return;
      setState(() {
        _monitoringOrchestrator = null;
        _isMonitoring = false;
        _monitorResults = isPartial
            ? mergeMonitoringResults(_monitorResults, report.pcs)
            : report.pcs;
        _monitorCompletedTargets = _monitorTargets.toSet();
        _monitorStatus = _monitorStopRequested
            ? 'Scan stopped'
            : isPartial
            ? 'Rescanned ${report.pcs.length} PC(s)'
            : 'Scan complete';
        _lastActionStatus = 'Scan: $_monitorStatus';
      });
    } on Object catch (error) {
      if (!mounted) return;
      setState(() {
        _monitoringOrchestrator = null;
        _isMonitoring = false;
        _monitorStatus = 'Could not start the scan';
        _lastActionStatus = 'Scan: $_monitorStatus';
      });
      _showErrorMessage('$error');
    }
  }

  void _setPinnedModules(PinnedModuleVersions pins) {
    final current = _pinnedModules;
    if (current != null &&
        current.audioDeviceCmdlets == pins.audioDeviceCmdlets &&
        current.displayConfig == pins.displayConfig) {
      return;
    }
    _pinnedModules = pins;
    // Filter matches depend on the pins.
    _monitoringFilterCache = Expando();
  }

  void _stopMonitoring() {
    if (_monitoringOrchestrator != null) {
      _monitoringOrchestrator!.cancel();
      setState(() {
        _monitorStopRequested = true;
        _monitorStatus = 'Stopping scan…';
        _lastActionStatus = 'Scan: $_monitorStatus';
      });
    } else {
      _showErrorMessage('The scan could not be stopped.');
    }
  }

  Future<void> _confirmUninstall({List<String>? targetsOverride}) async {
    if (_controlsLocked) {
      _showActionNeededMessage('Wait for the current operation to finish.');
      return;
    }
    final isSingleTarget = targetsOverride?.length == 1;
    final confirmed = await showDialog<bool>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Row(
          children: [
            const Icon(Icons.warning_amber_rounded),
            const SizedBox(width: 10),
            Text(
              isSingleTarget
                  ? 'Uninstall from ${targetsOverride!.single}?'
                  : 'Uninstall from selected PCs?',
            ),
          ],
        ),
        content: Text(
          'This removes CTS configuration, PowerShell modules, startup files, '
          'BGInfo files, and CTS desktop shortcuts from '
          '${isSingleTarget ? targetsOverride!.single : 'every selected PC'}. '
          'This action cannot be undone automatically.',
        ),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: const Text('Cancel'),
          ),
          FilledButton(
            key: const Key('confirmUninstallButton'),
            onPressed: () => Navigator.of(dialogContext).pop(true),
            style: FilledButton.styleFrom(
              backgroundColor: Theme.of(dialogContext).colorScheme.error,
              foregroundColor: Theme.of(dialogContext).colorScheme.onError,
            ),
            child: const Text('Uninstall'),
          ),
        ],
      ),
    );
    if (confirmed == true && mounted) {
      await _startUninstall(targetsOverride: targetsOverride);
    }
  }

  Future<void> _startUninstall({List<String>? targetsOverride}) async {
    FocusManager.instance.primaryFocus?.unfocus();
    final root = _projectRootController.text.trim();
    final workers = int.tryParse(_workersController.text.trim());

    if (!File(_join(root, 'utility_scripts\\uninstall.ps1')).existsSync()) {
      _showErrorMessage('utility_scripts\\uninstall.ps1 was not found.');
      return;
    }
    if (workers == null || workers < 1 || workers > maxWorkerLimit) {
      _showActionNeededMessage(
        'Maximum workers must be a whole number from 1 to $maxWorkerLimit.',
      );
      return;
    }

    final targets = targetsOverride ?? await _resolveOperationTargets();
    if (targets == null || !mounted) return;
    if (targets.isEmpty) {
      _showActionNeededMessage('No target PCs were provided.');
      return;
    }

    setState(() {
      _isUninstalling = true;
      _uninstallStatus = 'Uninstalling ${targets.length} target(s)…';
      _lastActionStatus = 'Uninstall: $_uninstallStatus';
      _detailedLogPath = null;
    });
    _log.clear();
    _log.publish();
    _logTargetSourceNote();
    final orchestrator = NativeOrchestrator(
      projectRoot: root,
      historyRoot: _deploymentHistoryRoot,
      maxWorkers: workers,
      onLog: (line) => _appendOutput(line, updateProgress: false),
    );
    _uninstallOrchestrator = orchestrator;
    try {
      final report = UninstallReport.fromJson(
        await orchestrator.uninstall(targets),
      );
      if (!mounted) return;
      final failures = report.pcs.where((result) => !result.success).length;
      setState(() {
        _uninstallOrchestrator = null;
        _isUninstalling = false;
        _detailedLogPath = report.logFile;
        _uninstallStatus = failures == 0
            ? 'Uninstall finished successfully'
            : 'Uninstall finished with issues ($failures failed)';
        _lastActionStatus = 'Uninstall: $_uninstallStatus';
      });
      if (failures > 0) {
        final details = report.pcs
            .where((result) => !result.success)
            .map(
              (result) => result.error.isEmpty
                  ? '${result.pc}: Uninstall failed.'
                  : '${result.pc}: ${result.error}',
            )
            .join('\n');
        _showErrorMessage('Uninstall finished with issues.\n\n$details');
      }
    } on Object catch (error) {
      if (!mounted) return;
      setState(() {
        _uninstallOrchestrator = null;
        _isUninstalling = false;
        _uninstallStatus = 'Could not start uninstall';
        _lastActionStatus = 'Uninstall: $_uninstallStatus';
      });
      _appendOutput('ERROR: $error', updateProgress: false);
      _showErrorMessage('Uninstall could not start.\n\n$error');
    }
  }

  void _stopUninstall() {
    final orchestrator = _uninstallOrchestrator;
    if (orchestrator == null) {
      _showErrorMessage('The uninstall process could not be stopped.');
      return;
    }
    orchestrator.cancel();
    setState(() {
      _uninstallStatus = 'Stopping uninstall…';
      _lastActionStatus = 'Uninstall: $_uninstallStatus';
    });
  }

  void _stopConfigurationOperation() {
    if (!_isBackingUp && !_isRestoring) {
      _showErrorMessage('The configuration operation could not be stopped.');
      return;
    }
    setState(() {
      _configurationStopRequested = true;
      if (_isBackingUp) {
        _backupStatus = 'Stopping backup after active targets finish…';
        _lastActionStatus = 'Backup: $_backupStatus';
      } else {
        _restoreStatus = 'Stopping restore after active targets finish…';
        _lastActionStatus = 'Restore: $_restoreStatus';
      }
    });
  }

  DeploymentReport _failedRetryReport(String target) {
    return DeploymentReport(
      logFile: '',
      pcs: [
        PcDeploymentResult(
          pc: target,
          highestSeverity: 'fatal',
          issues: const [
            DeploymentIssue(
              component: 'Orchestrator',
              severity: 'fatal',
              message: 'A structured deployment result was not available.',
            ),
          ],
          scripts: const [],
        ),
      ],
    );
  }

  void _appendOutput(
    String line, {
    ValueChanged<String>? onProgress,
    bool updateProgress = true,
  }) {
    if (!mounted) return;
    _log.add(line);
    if (updateProgress) _updateProgressFromLog(line);
    onProgress?.call(line);
    _scheduleUiFlush();
  }

  /// Coalesces log and progress changes into one rebuild per interval. A
  /// large run emits thousands of lines; rebuilding the page for each one
  /// made the app sluggish.
  /// Updates the operation status live region for per-target progress at
  /// most once a second, so a screen reader isn't flooded during a large
  /// backup or restore. Start and finish messages set it directly.
  void _announceProgress(String status) {
    final now = DateTime.now();
    if (now.difference(_lastProgressAnnouncement) <
        const Duration(seconds: 1)) {
      return;
    }
    _lastProgressAnnouncement = now;
    _lastActionStatus = status;
  }

  void _scheduleUiFlush() {
    if (_uiFlushTimer != null) return;
    _uiFlushTimer = Timer(_uiFlushInterval, _flushUiNow);
  }

  void _flushUiNow() {
    _uiFlushTimer?.cancel();
    _uiFlushTimer = null;
    if (!mounted) return;
    setState(() {});
    _log.publish();
  }

  static const Duration _uiFlushInterval = Duration(milliseconds: 200);

  PcProgress _progressForResult(PcDeploymentResult result) {
    if (result.issues.any(
      (issue) =>
          issue.component == 'Connectivity' &&
          issue.message.startsWith('Ping test failed'),
    )) {
      return PcProgress.offline;
    }
    return switch (result.highestSeverity.toLowerCase()) {
      'warning' => PcProgress.warning,
      'error' => PcProgress.error,
      'fatal' => PcProgress.fatal,
      _ => PcProgress.complete,
    };
  }

  void _appendReportScriptStatuses(DeploymentReport report) {
    _scriptResultsByPc = {
      ..._scriptResultsByPc,
      for (final pcResult in report.pcs) pcResult.pc: pcResult.scripts,
    };
    // One batch for the whole report rather than one append per script.
    _log.addAll([
      for (final pcResult in report.pcs)
        ..._scriptStatusLines(pcResult.pc, pcResult.scripts),
    ]);
    _flushUiNow();
  }

  static final RegExp _pathSeparatorPattern = RegExp(r'[\\/]');

  List<String> _scriptStatusLines(
    String pc,
    List<ScriptDeploymentResult> scripts,
  ) {
    return [
      for (final script in scripts)
        () {
          final scriptName = script.name.split(_pathSeparatorPattern).last;
          final severity = script.severity.toUpperCase();
          final detail = script.messages.isEmpty
              ? ''
              : ' — ${script.messages.join(' | ')}';
          return '$severity $pc: Script status: $scriptName ($severity)$detail';
        }(),
    ];
  }

  void _stopDeployment() {
    if (_deploymentOrchestrator != null) {
      _deploymentOrchestrator!.cancel();
      setState(() {
        _stopRequested = true;
        _status = 'Stopping deployment…';
        _lastActionStatus = 'Deployment: $_status';
      });
    } else {
      _showErrorMessage('The deployment process could not be stopped.');
    }
  }

  Color _severityColor(String severity) {
    final dark = Theme.of(context).brightness == Brightness.dark;
    return switch (severity.toLowerCase()) {
      'info' => dark ? const Color(0xff6dd58c) : const Color(0xff146c2e),
      'warning' => dark ? const Color(0xffffb95c) : const Color(0xff8a4a00),
      'error' ||
      'fatal' => dark ? const Color(0xffffb4ab) : const Color(0xffb3261e),
      'not_deployed' =>
        dark ? const Color(0xffc4c7c5) : const Color(0xff5f6368),
      _ => Theme.of(context).colorScheme.onSurfaceVariant,
    };
  }

  IconData _severityIcon(String severity) {
    return switch (severity.toLowerCase()) {
      'info' => Icons.check_circle,
      'warning' => Icons.warning_amber_rounded,
      'error' || 'fatal' => Icons.error,
      'not_deployed' => Icons.block,
      _ => Icons.help,
    };
  }

  String _scriptDisplayName(String path) {
    return scriptFileName(path);
  }

  String _resultLabel(String severity) {
    return switch (severity.toLowerCase()) {
      'info' => 'Complete',
      'warning' => 'Warning',
      'error' => 'Error',
      'fatal' => 'Fatal',
      'not_deployed' => 'Not deployed',
      _ => severity,
    };
  }

  void _showSuccessMessage(String message) {
    if (!mounted) return;
    ScaffoldMessenger.of(context)
      ..hideCurrentSnackBar()
      ..showSnackBar(SnackBar(content: Text(message)));
  }

  void _showErrorMessage(String message) {
    _showPersistentMessage(
      title: 'Error',
      message: message,
      icon: Icons.error_outline,
    );
  }

  void _showGroupedTargetIssues({
    required String title,
    required String summary,
    required List<TargetOperationIssue> issues,
  }) {
    if (!mounted || issues.isEmpty) return;
    final groups = groupTargetOperationIssues(issues);
    final hasErrors = issues.any(
      (issue) => issue.severity == TargetOperationIssueSeverity.error,
    );
    unawaited(
      showDialog<void>(
        context: context,
        builder: (dialogContext) {
          final colors = Theme.of(dialogContext).colorScheme;
          return AlertDialog(
            title: Row(
              children: [
                Icon(
                  hasErrors ? Icons.error_outline : Icons.warning_amber_rounded,
                  color: hasErrors ? colors.error : colors.tertiary,
                ),
                const SizedBox(width: 10),
                Expanded(child: Text(title)),
              ],
            ),
            content: SizedBox(
              width: 640,
              child: ConstrainedBox(
                constraints: const BoxConstraints(maxHeight: 520),
                child: Column(
                  mainAxisSize: MainAxisSize.min,
                  crossAxisAlignment: CrossAxisAlignment.stretch,
                  children: [
                    Text(summary),
                    const SizedBox(height: 14),
                    Flexible(
                      child: ListView.separated(
                        shrinkWrap: true,
                        itemCount: groups.length,
                        separatorBuilder: (_, _) => const SizedBox(height: 8),
                        itemBuilder: (context, index) {
                          final group = groups[index];
                          final isError =
                              group.severity ==
                              TargetOperationIssueSeverity.error;
                          final affectedLabel = group.pcs.length == 1
                              ? '1 PC affected'
                              : '${group.pcs.length} PCs affected';
                          final severityLabel = isError ? 'Error' : 'Warning';
                          return Container(
                            decoration: BoxDecoration(
                              border: Border.all(color: colors.outlineVariant),
                              borderRadius: BorderRadius.circular(10),
                            ),
                            child: ExpansionTile(
                              key: Key('targetIssueGroup-$index'),
                              leading: Icon(
                                isError
                                    ? Icons.error_outline
                                    : Icons.warning_amber_rounded,
                                color: isError ? colors.error : colors.tertiary,
                              ),
                              title: Text(group.message),
                              subtitle: Text('$severityLabel · $affectedLabel'),
                              children: [
                                Align(
                                  alignment: Alignment.centerLeft,
                                  child: Padding(
                                    padding: const EdgeInsets.fromLTRB(
                                      16,
                                      0,
                                      16,
                                      16,
                                    ),
                                    child: SelectableText(
                                      group.pcs.join('\n'),
                                      key: Key('targetIssuePcs-$index'),
                                    ),
                                  ),
                                ),
                              ],
                            ),
                          );
                        },
                      ),
                    ),
                  ],
                ),
              ),
            ),
            actions: [
              FilledButton(
                key: const Key('groupedIssuesCloseButton'),
                onPressed: () => Navigator.of(dialogContext).pop(),
                child: const Text('Close'),
              ),
            ],
          );
        },
      ),
    );
  }

  void _showActionNeededMessage(String message) {
    _showPersistentMessage(
      title: 'Action needed',
      message: message,
      icon: Icons.info_outline,
    );
  }

  void _showPersistentMessage({
    required String title,
    required String message,
    required IconData icon,
  }) {
    if (!mounted) return;
    unawaited(
      showDialog<void>(
        context: context,
        builder: (dialogContext) => AlertDialog(
          title: Row(
            children: [
              Icon(icon),
              const SizedBox(width: 10),
              Expanded(child: Text(title)),
            ],
          ),
          content: ConstrainedBox(
            constraints: const BoxConstraints(maxWidth: 520),
            child: SingleChildScrollView(child: SelectableText(message)),
          ),
          actions: [
            FilledButton(
              key: const Key('persistentMessageCloseButton'),
              onPressed: () => Navigator.of(dialogContext).pop(),
              child: const Text('Close'),
            ),
          ],
        ),
      ),
    );
  }

  @override
  Widget build(BuildContext context) {
    final textScale = MediaQuery.textScalerOf(context).scale(1);
    return Scaffold(
      appBar: AppBar(
        toolbarHeight: 72,
        titleSpacing: 20,
        title: Row(
          children: [
            ExcludeSemantics(
              child: Container(
                width: 42,
                height: 42,
                decoration: BoxDecoration(
                  color: Theme.of(context).colorScheme.primaryContainer,
                  borderRadius: BorderRadius.circular(12),
                ),
                child: Icon(
                  Icons.hub_outlined,
                  color: Theme.of(context).colorScheme.onPrimaryContainer,
                ),
              ),
            ),
            const SizedBox(width: 12),
            Expanded(
              child: Column(
                mainAxisAlignment: MainAxisAlignment.center,
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Semantics(
                    header: true,
                    child: Text(
                      'Windows Audio and Display Baseline Enforcer Orchestrator',
                      style: Theme.of(context).textTheme.titleLarge?.copyWith(
                        fontWeight: FontWeight.w700,
                        letterSpacing: -0.2,
                      ),
                    ),
                  ),
                  if (textScale <= 1.5)
                    Text(
                      'Deploy, scan, and verify managed endpoints',
                      maxLines: 1,
                      overflow: TextOverflow.ellipsis,
                      style: Theme.of(context).textTheme.bodySmall?.copyWith(
                        color: Theme.of(context).colorScheme.onSurfaceVariant,
                      ),
                    ),
                ],
              ),
            ),
          ],
        ),
        actions: [
          // Labelled when there's room; an icon with a tooltip otherwise.
          if (MediaQuery.sizeOf(context).width >= 900)
            TextButton.icon(
              key: const Key('appBarWallpaperDesignerButton'),
              onPressed: _controlsLocked ? null : _openWallpaperDesigner,
              icon: const Icon(Icons.wallpaper_outlined),
              label: const Text('Wallpaper designer'),
            )
          else
            IconButton(
              key: const Key('appBarWallpaperDesignerButton'),
              onPressed: _controlsLocked ? null : _openWallpaperDesigner,
              tooltip: 'Wallpaper designer',
              icon: const Icon(Icons.wallpaper_outlined),
            ),
          IconButton(
            key: const Key('checkForUpdatesButton'),
            onPressed:
                _checkingForUpdates || _installingUpdate || _controlsLocked
                ? null
                : _checkForUpdates,
            tooltip: 'Check for updates (version $applicationVersion)',
            icon: _checkingForUpdates || _installingUpdate
                ? const SizedBox.square(
                    dimension: 20,
                    child: CircularProgressIndicator(strokeWidth: 2),
                  )
                : const Icon(Icons.system_update_outlined),
          ),
          TextButton.icon(
            key: const Key('settingsButton'),
            onPressed: _controlsLocked ? null : _showSettingsDialog,
            icon: const Icon(Icons.settings_outlined),
            label: const Text('Settings'),
          ),
          IconButton(
            key: const Key('themeToggleButton'),
            onPressed: () {
              widget.onToggleTheme();
              _scheduleSettingsSave();
            },
            tooltip: widget.darkMode
                ? 'Switch to light mode'
                : 'Switch to dark mode',
            icon: Icon(widget.darkMode ? Icons.light_mode : Icons.dark_mode),
          ),
          const SizedBox(width: 8),
        ],
      ),
      body: SafeArea(
        child: FocusTraversalGroup(
          policy: ReadingOrderTraversalPolicy(),
          child: _buildUnifiedView(),
        ),
      ),
    );
  }

  Widget _buildUnifiedView() {
    return Scrollbar(
      controller: _pageScrollController,
      thumbVisibility: true,
      child: SingleChildScrollView(
        controller: _pageScrollController,
        padding: const EdgeInsets.fromLTRB(24, 24, 24, 40),
        child: Center(
          child: ConstrainedBox(
            constraints: const BoxConstraints(maxWidth: 1120),
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.stretch,
              children: [
                LayoutBuilder(
                  builder: (context, constraints) {
                    final textScale = MediaQuery.textScalerOf(context).scale(1);
                    final narrow =
                        constraints.maxWidth < 760 * textScale.clamp(1, 1.5);
                    final targetCard = _buildTargetsCard();
                    final featureCard = _buildFeaturesCard();
                    final logStorageCard = _buildLogStorageCard();
                    if (narrow) {
                      return Column(
                        crossAxisAlignment: CrossAxisAlignment.stretch,
                        children: [
                          targetCard,
                          const SizedBox(height: 16),
                          featureCard,
                          const SizedBox(height: 16),
                          logStorageCard,
                        ],
                      );
                    }
                    return Row(
                      crossAxisAlignment: CrossAxisAlignment.start,
                      children: [
                        Expanded(child: targetCard),
                        const SizedBox(width: 16),
                        Expanded(
                          child: Column(
                            crossAxisAlignment: CrossAxisAlignment.stretch,
                            children: [
                              featureCard,
                              const SizedBox(height: 16),
                              logStorageCard,
                            ],
                          ),
                        ),
                      ],
                    );
                  },
                ),
                const SizedBox(height: 16),
                _buildRunCard(),
                const SizedBox(height: 16),
                _buildMonitoringResultsSection(),
              ],
            ),
          ),
        ),
      ),
    );
  }

  Widget _buildSectionHeading({
    required IconData icon,
    required String title,
    String? description,
    Widget? trailing,
  }) {
    final colors = Theme.of(context).colorScheme;
    return Row(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        ExcludeSemantics(
          child: Container(
            width: 40,
            height: 40,
            decoration: BoxDecoration(
              color: colors.primaryContainer,
              borderRadius: BorderRadius.circular(11),
            ),
            child: Icon(icon, size: 21, color: colors.onPrimaryContainer),
          ),
        ),
        const SizedBox(width: 12),
        Expanded(
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Semantics(
                header: true,
                child: Text(
                  title,
                  style: Theme.of(context).textTheme.titleLarge?.copyWith(
                    fontWeight: FontWeight.w700,
                    letterSpacing: -0.2,
                  ),
                ),
              ),
              if (description != null) ...[
                const SizedBox(height: 2),
                Text(
                  description,
                  style: Theme.of(context).textTheme.bodyMedium
                      ?.copyWith(color: colors.onSurfaceVariant),
                ),
              ],
            ],
          ),
        ),
        ?trailing,
      ],
    );
  }

  Widget _buildMonitoringResultsSection() {
    final view = _monitoringView();
    final filteredResults = view.filteredResults;
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _buildSectionHeading(
              icon: Icons.monitor_heart_outlined,
              title: 'Scan results',
              description: 'Read-only scan of WADBE files, shortcuts, BGInfo, and installed PowerShell modules.',
              trailing: _monitorResults.isEmpty
                  ? null
                  : _buildCollapseToggle(
                      key: const Key('monitoringResultsToggle'),
                      title: 'Scan results',
                      expanded: _monitoringResultsExpanded,
                      onToggle: () => setState(
                        () => _monitoringResultsExpanded =
                            !_monitoringResultsExpanded,
                      ),
                    ),
            ),
            const SizedBox(height: 12),
            Semantics(
              container: true,
              liveRegion: true,
              label: 'Scan status: $_monitorStatus',
              child: ExcludeSemantics(
                child: Text(
                  _monitorStatus,
                  key: const Key('monitoringStatusText'),
                  style: Theme.of(context).textTheme.labelLarge
                      ?.copyWith(color: Theme.of(context).colorScheme.primary),
                ),
              ),
            ),
            if (_monitorResults.isNotEmpty && !_monitoringResultsExpanded) ...[
              const SizedBox(height: 8),
              Text(
                _monitoringSummaryText(view),
                key: const Key('monitoringResultsSummary'),
              ),
            ] else if (_monitorResults.isNotEmpty) ...[
              const SizedBox(height: 16),
              const Divider(),
              const SizedBox(height: 8),
              Row(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Expanded(
                    child: _buildPcSearchField(
                      key: const Key('monitoringPcSearchField'),
                      controller: _monitoringSearchController,
                      label: 'Find a scanned PC',
                      choices: _monitorResults.map((result) => result.pc),
                      onChanged: (value) =>
                          setState(() => _monitoringSearch = value),
                    ),
                  ),
                  const SizedBox(width: 12),
                  Expanded(
                    child: _buildPcSearchField(
                      key: const Key('monitoringDeviceSearchField'),
                      controller: _monitoringDeviceSearchController,
                      label: 'Find a device',
                      hintText: 'Search audio or display devices',
                      helperText: 'Use multiple words to find PCs containing multiple devices.',
                      clearTooltip: 'Clear device search',
                      choices: view.deviceNames,
                      onChanged: (value) =>
                          setState(() => _monitoringDeviceSearch = value),
                    ),
                  ),
                ],
              ),
              const SizedBox(height: 10),
              LayoutBuilder(
                builder: (context, constraints) {
                  final dropdown = DropdownButtonFormField<MonitoringFilter>(
                    key: const Key('monitoringReportFilter'),
                    initialValue: _monitorFilter,
                    isExpanded: true,
                    decoration: const InputDecoration(
                      labelText: 'Scan report',
                      border: OutlineInputBorder(),
                      isDense: true,
                    ),
                    items: [
                      for (final filter in MonitoringFilter.values)
                        DropdownMenuItem(
                          value: filter,
                          child: Text(
                            _monitoringFilterLabelWithCount(filter),
                            maxLines: 1,
                            softWrap: false,
                            overflow: TextOverflow.ellipsis,
                          ),
                        ),
                    ],
                    onChanged: _controlsLocked
                        ? null
                        : (filter) {
                            if (filter != null) {
                              setState(() => _monitorFilter = filter);
                            }
                          },
                  );
                  final reportActions = Wrap(
                    spacing: 8,
                    runSpacing: 8,
                    children: [
                      OutlinedButton.icon(
                        key: const Key('copyMonitoringReportButton'),
                        onPressed: filteredResults.isEmpty
                            ? null
                            : () => _copyMonitoringReport(filteredResults),
                        icon: const Icon(Icons.content_copy_rounded, size: 18),
                        label: const Text('Copy PC list'),
                      ),
                      OutlinedButton.icon(
                        key: const Key('exportMonitoringReportButton'),
                        onPressed:
                            filteredResults.isEmpty ||
                                _isExportingMonitoringReport
                            ? null
                            : () => _chooseMonitoringExportFormat(
                                filteredResults,
                              ),
                        icon: const Icon(Icons.download_outlined, size: 18),
                        label: const Text('Export'),
                      ),
                    ],
                  );
                  final pcActions = Wrap(
                    alignment: WrapAlignment.end,
                    spacing: 8,
                    runSpacing: 8,
                    children: [
                      FilledButton.tonalIcon(
                        key: const Key('restoreMissingConfigsButton'),
                        onPressed: _controlsLocked || !view.anyRestorable
                            ? null
                            : _restoreAllMissingFromBackups,
                        icon: const Icon(
                          Icons.settings_backup_restore_rounded,
                          size: 20,
                        ),
                        label: const Text('Restore all missing configs'),
                      ),
                      FilledButton.tonalIcon(
                        key: const Key('redeployMonitoringReportButton'),
                        onPressed: _controlsLocked || filteredResults.isEmpty
                            ? null
                            : () => _startDeployment(
                                targetsOverride: filteredResults
                                    .map((result) => result.pc)
                                    .toList(),
                              ),
                        icon: const Icon(Icons.restart_alt_rounded, size: 20),
                        label: const Text('Redeploy selected'),
                      ),
                      FilledButton.tonalIcon(
                        key: const Key('remonitorMonitoringReportButton'),
                        onPressed: _controlsLocked || filteredResults.isEmpty
                            ? null
                            : () => _startMonitoring(
                                targetsOverride: filteredResults
                                    .map((result) => result.pc)
                                    .toList(),
                              ),
                        icon: const Icon(Icons.manage_search_rounded, size: 20),
                        label: const Text('Rescan selected'),
                      ),
                    ],
                  );
                  final textScale = MediaQuery.textScalerOf(context).scale(1);
                  final pcActionsRow = Align(
                    alignment: Alignment.centerRight,
                    child: pcActions,
                  );
                  if (constraints.maxWidth < 560 * textScale.clamp(1, 1.5)) {
                    return Column(
                      crossAxisAlignment: CrossAxisAlignment.stretch,
                      children: [
                        dropdown,
                        const SizedBox(height: 10),
                        Align(
                          alignment: Alignment.centerRight,
                          child: reportActions,
                        ),
                        const SizedBox(height: 10),
                        pcActionsRow,
                      ],
                    );
                  }
                  return Column(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      Row(
                        crossAxisAlignment: CrossAxisAlignment.end,
                        children: [
                          Expanded(child: dropdown),
                          const SizedBox(width: 12),
                          reportActions,
                        ],
                      ),
                      const SizedBox(height: 10),
                      pcActionsRow,
                    ],
                  );
                },
              ),
              const SizedBox(height: 10),
              Text(
                '${_monitoringFilterLabel(_monitorFilter)} · ${filteredResults.length} PC(s)',
                style: Theme.of(context).textTheme.titleMedium,
              ),
              const SizedBox(height: 10),
              if (filteredResults.isEmpty)
                const Card(
                  child: Padding(
                    padding: EdgeInsets.all(20),
                    child: Center(
                      child: Text('No PCs match this report and search.'),
                    ),
                  ),
                ),
              _buildLazyTileGrid(
                key: const Key('monitoringResultsGrid'),
                itemCount: filteredResults.length,
                itemBuilder: (context, index) =>
                    _buildMonitoringResultTile(filteredResults[index]),
              ),
            ] else if (!_isMonitoring) ...[
              const SizedBox(height: 16),
              Container(
                padding: const EdgeInsets.all(16),
                decoration: BoxDecoration(
                  color: Theme.of(context).colorScheme.surfaceContainerHighest,
                  borderRadius: BorderRadius.circular(10),
                ),
                child: const Text(
                  'Select the targets above, then choose Scan to inspect them.',
                ),
              ),
            ],
          ],
        ),
      ),
    );
  }

  bool _matchesPcSearch(String pc, String search) =>
      pc.toLowerCase().contains(search.trim().toLowerCase());

  Widget _buildPcSearchField({
    required Key key,
    required TextEditingController controller,
    required String label,
    required Iterable<String> choices,
    required ValueChanged<String> onChanged,
    String hintText = 'Start typing a PC name',
    String? helperText,
    String clearTooltip = 'Clear PC search',
  }) {
    return Autocomplete<String>(
      initialValue: controller.value,
      displayStringForOption: (pc) => pc,
      optionsBuilder: (value) => filterPcChoices(choices, value.text),
      onSelected: (pc) {
        controller.value = TextEditingValue(
          text: pc,
          selection: TextSelection.collapsed(offset: pc.length),
        );
        onChanged(pc);
      },
      fieldViewBuilder: (context, fieldController, focusNode, onSubmitted) {
        return TextField(
          key: key,
          controller: fieldController,
          focusNode: focusNode,
          decoration: InputDecoration(
            labelText: label,
            hintText: hintText,
            helperText: helperText,
            prefixIcon: const Icon(Icons.search),
            suffixIcon: fieldController.text.isEmpty
                ? null
                : IconButton(
                    tooltip: clearTooltip,
                    onPressed: () {
                      fieldController.clear();
                      controller.clear();
                      onChanged('');
                      focusNode.requestFocus();
                    },
                    icon: const Icon(Icons.clear),
                  ),
            border: const OutlineInputBorder(),
            isDense: true,
          ),
          onChanged: (value) {
            controller.text = value;
            onChanged(value);
          },
        );
      },
    );
  }

  String _monitoringFilterLabel(MonitoringFilter filter) {
    return switch (filter) {
      MonitoringFilter.all => 'All PCs',
      MonitoringFilter.healthy => 'Healthy',
      MonitoringFilter.failedChecks => 'Failed Checks',
      MonitoringFilter.offline => 'Offline PCs',
      MonitoringFilter.winRmUnavailable => 'WinRM Unavailable',
      MonitoringFilter.missingDeployment => 'Missing CTS Deployment',
      MonitoringFilter.missingAudioConfiguration =>
        'Missing Audio Configuration',
      MonitoringFilter.missingDisplayConfiguration =>
        'Missing Display Configuration',
      MonitoringFilter.missingAudioOrDisplayConfiguration =>
        'Missing Audio or Display Configuration',
      MonitoringFilter.missingLogoutShortcut => 'Missing Log Out Shortcut',
      MonitoringFilter.missingRebootShortcut => 'Missing Reboot Shortcut',
      MonitoringFilter.missingBgInfo => 'Missing BGInfo Deployment',
      MonitoringFilter.missingWallpaperOverlay =>
        'Missing Wallpaper Overlay Deployment',
      MonitoringFilter.missingAudioDeviceCmdlets =>
        'Missing AudioDeviceCmdlets',
      MonitoringFilter.missingDisplayConfig => 'Missing DisplayConfig',
      MonitoringFilter.audioDeviceCmdletsNotPinned =>
        'AudioDeviceCmdlets Not Pinned Version '
            '(${_pinnedModules?.audioDeviceCmdlets ?? 'pin unknown'})',
      MonitoringFilter.displayConfigNotPinned =>
        'DisplayConfig Not Pinned Version '
            '(${_pinnedModules?.displayConfig ?? 'pin unknown'})',
    };
  }

  String _monitoringFilterLabelWithCount(MonitoringFilter filter) {
    return '${_monitoringFilterLabel(filter)} '
        '(${_monitoringView().filterCounts[filter] ?? 0})';
  }

  bool _matchesMonitoringFilter(
    MonitoringPcResult result,
    MonitoringFilter filter,
  ) => _monitoringFiltersFor(result).contains(filter);

  /// Every filter [result] matches. Cached per result: the page asks for
  /// this many times per rebuild (counts, the list and each tile).
  Set<MonitoringFilter> _monitoringFiltersFor(MonitoringPcResult result) {
    return _monitoringFilterCache[result] ??= {
      for (final filter in MonitoringFilter.values)
        if (_computeMonitoringFilterMatch(result, filter)) filter,
    };
  }

  bool _computeMonitoringFilterMatch(
    MonitoringPcResult result,
    MonitoringFilter filter,
  ) {
    final intent = result.deploymentIntent;
    final deploymentStatus = _monitoringComponentStatus(
      result,
      present: result.ctsDeployed,
      intended: true,
    );
    final audioStatus = _monitoringComponentStatus(
      result,
      present: result.audioConfigured,
      intended: intent?.audioRecall,
    );
    final displayStatus = _monitoringComponentStatus(
      result,
      present: result.displayConfigured,
      intended: intent?.displayRecall,
    );
    final logoutStatus = _monitoringComponentStatus(
      result,
      present: result.logoutShortcut,
      intended: intent?.desktopShortcuts,
    );
    final rebootStatus = _monitoringComponentStatus(
      result,
      present: result.rebootShortcut,
      intended: intent?.desktopShortcuts,
    );
    final bgInfoStatus = _monitoringComponentStatus(
      result,
      present: result.bgInfoDeployed,
      intended: intent?.bgInfoInstall,
    );
    final wallpaperOverlayStatus = _monitoringComponentStatus(
      result,
      present: result.wallpaperOverlayDeployed,
      intended: intent?.wallpaperOverlayInstall ?? false,
    );
    final audioModuleStatus = _monitoringComponentStatus(
      result,
      present: result.audioDeviceCmdletsVersions.isNotEmpty,
      intended: intent?.audioRecall,
    );
    final displayModuleStatus = _monitoringComponentStatus(
      result,
      present: result.displayConfigVersions.isNotEmpty,
      intended: intent?.displayRecall,
    );
    final componentStatuses = [
      deploymentStatus,
      audioStatus,
      displayStatus,
      logoutStatus,
      rebootStatus,
      bgInfoStatus,
      wallpaperOverlayStatus,
      audioModuleStatus,
      displayModuleStatus,
    ];
    final hasFailedCheck =
        !result.online ||
        !result.winRm ||
        componentStatuses.contains(MonitoringComponentStatus.missing);
    return switch (filter) {
      MonitoringFilter.all => true,
      MonitoringFilter.healthy => isHealthyMonitoringResult(result),
      MonitoringFilter.failedChecks => hasFailedCheck,
      MonitoringFilter.offline => !result.online,
      MonitoringFilter.winRmUnavailable => result.online && !result.winRm,
      MonitoringFilter.missingDeployment =>
        deploymentStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingAudioConfiguration =>
        audioStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingDisplayConfiguration =>
        displayStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingAudioOrDisplayConfiguration =>
        audioStatus == MonitoringComponentStatus.missing ||
            displayStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingLogoutShortcut =>
        logoutStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingRebootShortcut =>
        rebootStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingBgInfo =>
        bgInfoStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingWallpaperOverlay =>
        wallpaperOverlayStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingAudioDeviceCmdlets =>
        audioModuleStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.missingDisplayConfig =>
        displayModuleStatus == MonitoringComponentStatus.missing,
      MonitoringFilter.audioDeviceCmdletsNotPinned =>
        audioModuleStatus == MonitoringComponentStatus.present &&
            _pinnedModules?.audioDeviceCmdlets != null &&
            !isAtPinnedVersion(
              result.audioDeviceCmdletsVersions,
              _pinnedModules!.audioDeviceCmdlets!,
            ),
      MonitoringFilter.displayConfigNotPinned =>
        displayModuleStatus == MonitoringComponentStatus.present &&
            _pinnedModules?.displayConfig != null &&
            !isAtPinnedVersion(
              result.displayConfigVersions,
              _pinnedModules!.displayConfig!,
            ),
    };
  }

  /// Filtered results, per-filter counts and search suggestions for the
  /// monitoring section, recomputed only when their inputs change rather
  /// than on every rebuild (a large run rebuilds the page often).
  _MonitoringView _monitoringView() {
    final key = (
      _monitorResults,
      _monitorFilter,
      _monitoringSearch,
      _monitoringDeviceSearch,
      _pinnedModules,
    );
    final cached = _monitoringViewCache;
    if (cached != null && cached.matches(key)) return cached;
    final counts = <MonitoringFilter, int>{};
    for (final result in _monitorResults) {
      for (final filter in _monitoringFiltersFor(result)) {
        counts[filter] = (counts[filter] ?? 0) + 1;
      }
    }
    final view = _MonitoringView(
      key: key,
      filteredResults: _monitorResults
          .where((result) => _matchesMonitoringFilter(result, _monitorFilter))
          .where((result) => _matchesPcSearch(result.pc, _monitoringSearch))
          .where(
            (result) =>
                matchesMonitoringDeviceSearch(result, _monitoringDeviceSearch),
          )
          .toList(),
      filterCounts: counts,
      deviceNames: _monitorResults.expand(monitoringDeviceNames).toSet(),
      anyRestorable: _monitorResults.any(
        (result) => missingConfigurationFilesForRestore(result).isNotEmpty,
      ),
    );
    _monitoringViewCache = view;
    return view;
  }

  MonitoringComponentStatus _monitoringComponentStatus(
    MonitoringPcResult result, {
    required bool present,
    bool? intended,
  }) {
    if (!result.online || !result.winRm) {
      return MonitoringComponentStatus.unknown;
    }
    if (present) return MonitoringComponentStatus.present;
    if (result.isUninstalled) return MonitoringComponentStatus.notDeployed;
    if (intended == false) return MonitoringComponentStatus.notDeployed;
    return MonitoringComponentStatus.missing;
  }

  Future<void> _copyMonitoringReport(List<MonitoringPcResult> results) async {
    await Clipboard.setData(
      ClipboardData(text: results.map((result) => result.pc).join('\r\n')),
    );
    if (!mounted) return;
    _showSuccessMessage(
      'Copied ${results.length} PC(s) from ${_monitoringFilterLabel(_monitorFilter)}.',
    );
  }

  Future<void> _chooseMonitoringExportFormat(
    List<MonitoringPcResult> results,
  ) async {
    final format = await showDialog<MonitoringExportFormat>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: const Text('Export scan report'),
        content: const Text('Choose a file type for the exported report.'),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('Cancel'),
          ),
          OutlinedButton.icon(
            key: const Key('exportMonitoringCsvOption'),
            onPressed: () =>
                Navigator.of(dialogContext).pop(MonitoringExportFormat.csv),
            icon: const Icon(Icons.table_view_outlined),
            label: const Text('CSV'),
          ),
          FilledButton.icon(
            key: const Key('exportMonitoringPdfOption'),
            onPressed: () =>
                Navigator.of(dialogContext).pop(MonitoringExportFormat.pdf),
            icon: const Icon(Icons.picture_as_pdf_outlined),
            label: const Text('PDF'),
          ),
        ],
      ),
    );
    if (format != null && mounted) {
      await _exportMonitoringReport(results, format);
    }
  }

  Future<void> _exportMonitoringReport(
    List<MonitoringPcResult> results,
    MonitoringExportFormat format,
  ) async {
    final extension = format.name;
    final now = DateTime.now();
    final stamp =
        '${now.year.toString().padLeft(4, '0')}'
        '${now.month.toString().padLeft(2, '0')}'
        '${now.day.toString().padLeft(2, '0')}-'
        '${now.hour.toString().padLeft(2, '0')}'
        '${now.minute.toString().padLeft(2, '0')}';
    try {
      final location = await getSaveLocation(
        suggestedName: 'scan-report-$stamp.$extension',
        acceptedTypeGroups: [
          XTypeGroup(
            label: format == MonitoringExportFormat.csv
                ? 'CSV report'
                : 'PDF report',
            extensions: [extension],
          ),
        ],
      );
      if (location == null || !mounted) return;
      setState(() => _isExportingMonitoringReport = true);
      final searchParts = <String>[
        if (_monitoringSearch.trim().isNotEmpty)
          'PC search: ${_monitoringSearch.trim()}',
        if (_monitoringDeviceSearch.trim().isNotEmpty)
          'device search: ${_monitoringDeviceSearch.trim()}',
      ];
      final scope = searchParts.isEmpty
          ? _monitoringFilterLabel(_monitorFilter)
          : '${_monitoringFilterLabel(_monitorFilter)}; ${searchParts.join('; ')}';
      final report = MonitoringExportReport(
        generatedAt: now,
        scope: scope,
        entries: results.map(_buildMonitoringExportEntry).toList(),
      );
      var path = location.path;
      if (!path.toLowerCase().endsWith('.$extension')) {
        path = '$path.$extension';
      }
      if (format == MonitoringExportFormat.csv) {
        await File(path).writeAsString('\uFEFF${buildMonitoringCsv(report)}');
      } else {
        await File(path).writeAsBytes(await buildMonitoringPdf(report));
      }
      if (!mounted) return;
      _showSuccessMessage('${extension.toUpperCase()} report saved to $path');
    } on Object catch (error) {
      if (!mounted) return;
      _showErrorMessage('Could not export the scan report: $error');
    } finally {
      if (mounted) setState(() => _isExportingMonitoringReport = false);
    }
  }

  MonitoringExportEntry _buildMonitoringExportEntry(MonitoringPcResult result) {
    final intent = result.deploymentIntent;
    final audio = result.audioConfiguration;
    final display = result.displayConfiguration;
    String check(bool present, bool? intended) => _monitoringStatusLabel(
      _monitoringComponentStatus(result, present: present, intended: intended),
    );

    String audioValue(String key) {
      final value = audio?.levels[key];
      return value == null ? 'Not available' : '$value';
    }

    String muteValue(String key) {
      final value = audio?.levels[key];
      return value is bool ? (value ? 'Muted' : 'Unmuted') : 'Unknown';
    }

    String selectedDevice(String type, String property) {
      final matches = audio?.devices.where(
        (device) => device['Type'] == type && device[property] == true,
      );
      if (matches == null || matches.isEmpty) return 'Not available';
      return matches.map((device) => device['Name']).join('; ');
    }

    final monitorSummary = display?.monitors
        .map((monitor) {
          final refresh = monitor.refreshRate == null
              ? ''
              : ', ${monitor.refreshRate!.toStringAsFixed(2)} Hz';
          final primary = monitor.primary ? ', primary' : '';
          return '#${monitor.number} ${monitor.label}: ${monitor.width}x${monitor.height} at (${monitor.x}, ${monitor.y}), rotation ${monitor.rotation}$refresh$primary';
        })
        .join('; ');

    return MonitoringExportEntry(
      pc: result.pc,
      status: _monitoringOverallLabel(result),
      lastScanned: result.scannedAt.isEmpty
          ? 'Not available'
          : result.scannedAt,
      deploymentRecorded: intent?.recordedAt.isNotEmpty == true
          ? intent!.recordedAt
          : 'Not available',
      connectivity: {
        'Online': _yesNo(result.online),
        'WinRM available': _yesNo(result.winRm),
        'Scan error': result.error,
      },
      deployment: {
        'CTS deployment': check(result.ctsDeployed, true),
        'Audio configuration check': check(
          result.audioConfigured,
          intent?.audioRecall,
        ),
        'Display configuration check': check(
          result.displayConfigured,
          intent?.displayRecall,
        ),
        'Log Out shortcut': check(
          result.logoutShortcut,
          intent?.desktopShortcuts,
        ),
        'Reboot shortcut': check(
          result.rebootShortcut,
          intent?.desktopShortcuts,
        ),
        'BGInfo deployment': check(
          result.bgInfoDeployed,
          intent?.bgInfoInstall,
        ),
        'BGInfo executable': _yesNo(result.bgInfoExecutable),
        'BGInfo profile': _yesNo(result.bgInfoProfile),
        'BGInfo background': _yesNo(result.bgInfoBackground),
        'BGInfo startup': _yesNo(result.bgInfoStartup),
        'BGInfo startup method': result.bgInfoStartupMethod,
        'Wallpaper Overlay deployment': check(
          result.wallpaperOverlayDeployed,
          intent?.wallpaperOverlayInstall ?? false,
        ),
        'Wallpaper Overlay renderer': _yesNo(result.wallpaperOverlayRenderer),
        'Wallpaper Overlay layout': _yesNo(result.wallpaperOverlayConfig),
        'Wallpaper Overlay background': _yesNo(
          result.wallpaperOverlayBackground,
        ),
        'Wallpaper Overlay startup': _yesNo(result.wallpaperOverlayStartup),
        'Wallpaper Overlay startup method':
            result.wallpaperOverlayStartupMethod,
        'Deployment requested audio recall': intent == null
            ? 'Unknown'
            : _yesNo(intent.audioRecall),
        'Deployment requested display recall': intent == null
            ? 'Unknown'
            : _yesNo(intent.displayRecall),
        'Deployment requested BGInfo': intent == null
            ? 'Unknown'
            : _yesNo(intent.bgInfoInstall),
        'Deployment requested Wallpaper Overlay': intent == null
            ? 'Unknown'
            : _yesNo(intent.wallpaperOverlayInstall),
        'Deployment requested shortcuts': intent == null
            ? 'Unknown'
            : _yesNo(intent.desktopShortcuts),
        'Uninstall recorded': result.uninstallRecordedAt,
      },
      audio: {
        'Audio snapshot error': result.audioConfigurationError,
        'Playback volume': audioValue('PlaybackVolume'),
        'Playback mute': muteValue('PlaybackMute'),
        'Playback communications volume': audioValue(
          'PlaybackCommunicationVolume',
        ),
        'Playback communications mute': muteValue('PlaybackCommunicationMute'),
        'Recording volume': audioValue('RecordingVolume'),
        'Recording mute': muteValue('RecordingMute'),
        'Recording communications volume': audioValue(
          'RecordingCommunicationVolume',
        ),
        'Recording communications mute': muteValue(
          'RecordingCommunicationMute',
        ),
        'Default playback device': selectedDevice('Playback', 'Default'),
        'Playback communications device': selectedDevice(
          'Playback',
          'DefaultCommunication',
        ),
        'Default recording device': selectedDevice('Recording', 'Default'),
        'Recording communications device': selectedDevice(
          'Recording',
          'DefaultCommunication',
        ),
        'Audio devices':
            audio?.devices
                .map((device) => '${device['Name']} (${device['Type']})')
                .join('; ') ??
            'Not available',
      },
      display: {
        'Display snapshot error': result.displayConfigurationError,
        'Display mode': display?.mode ?? 'Not available',
        'Active displays': display == null
            ? 'Not available'
            : '${display.monitors.length}',
        'Display details': monitorSummary ?? 'Not available',
      },
      software: {
        'AudioDeviceCmdlets versions': result.audioDeviceCmdletsVersions.join(
          '; ',
        ),
        'DisplayConfig versions': result.displayConfigVersions.join('; '),
      },
    );
  }

  String _monitoringOverallLabel(MonitoringPcResult result) {
    if (!result.online) return 'Offline';
    if (!result.winRm) return 'WinRM unavailable';
    if (result.isUninstalled) return 'Uninstalled';
    if (!result.ctsDeployed) return 'Missing deployment';
    return _matchesMonitoringFilter(result, MonitoringFilter.failedChecks)
        ? 'Attention needed'
        : 'Healthy';
  }

  Widget _buildMonitoringResultTile(MonitoringPcResult result) {
    final Color overallColor;
    final IconData overallIcon;
    final String overallLabel;
    if (!result.online) {
      overallColor = _pcProgressColor(PcProgress.offline);
      overallIcon = Icons.cloud_off;
      overallLabel = _monitoringOverallLabel(result);
    } else if (!result.winRm) {
      overallColor = _pcProgressColor(PcProgress.error);
      overallIcon = Icons.error;
      overallLabel = _monitoringOverallLabel(result);
    } else if (result.isUninstalled) {
      overallColor = _monitoringStatusColor(
        MonitoringComponentStatus.notDeployed,
      );
      overallIcon = Icons.delete_outline;
      overallLabel = _monitoringOverallLabel(result);
    } else if (!result.ctsDeployed) {
      overallColor = _pcProgressColor(PcProgress.warning);
      overallIcon = Icons.warning_amber_rounded;
      overallLabel = _monitoringOverallLabel(result);
    } else {
      final fullyConfigured = !_matchesMonitoringFilter(
        result,
        MonitoringFilter.failedChecks,
      );
      overallColor = _pcProgressColor(
        fullyConfigured ? PcProgress.complete : PcProgress.warning,
      );
      overallIcon = fullyConfigured
          ? Icons.check_circle
          : Icons.warning_amber_rounded;
      overallLabel = fullyConfigured ? 'Healthy' : 'Attention needed';
    }

    return Semantics(
      button: true,
      label: '${result.pc}. Scan status: $overallLabel. Open details.',
      child: ExcludeSemantics(
        child: Card(
          key: Key('monitorResult-${result.pc}'),
          clipBehavior: Clip.antiAlias,
          child: InkWell(
            onTap: () => _showMonitoringDetails(result),
            child: ConstrainedBox(
              constraints: const BoxConstraints(minHeight: 84),
              child: Padding(
                padding: const EdgeInsets.symmetric(
                  horizontal: 12,
                  vertical: 12,
                ),
                child: Row(
                  children: [
                    Icon(overallIcon, color: overallColor, size: 22),
                    const SizedBox(width: 8),
                    Expanded(
                      child: Tooltip(
                        message: result.pc,
                        child: Column(
                          mainAxisAlignment: MainAxisAlignment.center,
                          crossAxisAlignment: CrossAxisAlignment.start,
                          children: [
                            Text(
                              truncateComputerName(result.pc),
                              maxLines: 1,
                              overflow: TextOverflow.clip,
                              style: const TextStyle(
                                fontWeight: FontWeight.w600,
                              ),
                            ),
                            Text(
                              overallLabel,
                              maxLines: 1,
                              overflow: TextOverflow.ellipsis,
                              style: Theme.of(context).textTheme.labelMedium
                                  ?.copyWith(color: overallColor),
                            ),
                          ],
                        ),
                      ),
                    ),
                    const Icon(Icons.chevron_right_rounded, size: 20),
                  ],
                ),
              ),
            ),
          ),
        ),
      ),
    );
  }

  Future<void> _showMonitoringDetails(MonitoringPcResult result) async {
    var currentResult = result;
    var operationRunning = false;
    var operationStatus = '';
    await showDialog<void>(
      context: context,
      builder: (dialogContext) => StatefulBuilder(
        builder: (context, setDialogState) {
          Future<void> runOperation(
            String label,
            Future<void> Function() operation,
          ) async {
            if (operationRunning) return;
            setDialogState(() {
              operationRunning = true;
              operationStatus = '$label in progress…';
            });
            Object? operationError;
            try {
              await operation();
            } on Object catch (error) {
              operationError = error;
            }
            if (!mounted || !dialogContext.mounted) return;
            setDialogState(() => operationStatus = 'Re-scanning ${result.pc}…');
            try {
              currentResult = await _rescanMonitoringTarget(result.pc);
              if (!mounted || !dialogContext.mounted) return;
              setDialogState(() {
                operationRunning = false;
                operationStatus = operationError == null
                    ? '$label finished · details refreshed'
                    : '$label failed · details refreshed';
              });
              if (operationError != null) {
                _showErrorMessage(
                  '$label could not be completed.\n\n$operationError',
                );
              }
            } on Object catch (error) {
              if (!mounted || !dialogContext.mounted) return;
              setDialogState(() {
                operationRunning = false;
                operationStatus = 'Could not refresh details';
              });
              _showErrorMessage(
                '${operationError == null ? '$label finished' : '$label failed'}, '
                'but ${result.pc} could not be re-scanned.\n\n$error',
              );
            }
          }

          return PopScope(
            canPop: !operationRunning,
            child: AlertDialog(
              title: Row(
                children: [
                  const Icon(Icons.monitor_heart_outlined),
                  const SizedBox(width: 10),
                  Expanded(child: Text(result.pc)),
                ],
              ),
              content: SizedBox(
                width: 650,
                child: SingleChildScrollView(
                  child: _buildMonitoringDetailsContent(
                    dialogContext,
                    currentResult,
                    operationRunning: operationRunning,
                    operationStatus: operationStatus,
                    onMonitor: () => runOperation('Scan', () async {}),
                    onUninstall: () => runOperation(
                      'Uninstall',
                      () => _confirmUninstall(targetsOverride: [result.pc]),
                    ),
                    onBackup: () => runOperation(
                      'Backup',
                      () => _startBackup(targetsOverride: [result.pc]),
                    ),
                    onRestore: () => runOperation(
                      'Restore',
                      () => _startRestoreConfig(targetsOverride: [result.pc]),
                    ),
                    onDeploy: () => runOperation('Deploy', () async {
                      await _startDeployment(targetsOverride: [result.pc]);
                    }),
                  ),
                ),
              ),
              actions: [
                if (operationRunning && (_isBackingUp || _isRestoring))
                  OutlinedButton.icon(
                    key: const Key('monitoringDetailStopConfigButton'),
                    onPressed: _configurationStopRequested
                        ? null
                        : _stopConfigurationOperation,
                    icon: const Icon(Icons.stop),
                    label: Text(
                      _configurationStopRequested
                          ? 'Stopping…'
                          : _isBackingUp
                          ? 'Stop backup'
                          : 'Stop restore',
                    ),
                  ),
                FilledButton(
                  onPressed: operationRunning
                      ? null
                      : () => Navigator.of(dialogContext).pop(),
                  child: const Text('Close'),
                ),
              ],
            ),
          );
        },
      ),
    );
  }

  Future<MonitoringPcResult> _rescanMonitoringTarget(String pc) async {
    final root = _projectRootController.text.trim();
    if (!File(_join(root, 'utility_scripts\\MonitorTarget.ps1')).existsSync()) {
      throw StateError('utility_scripts\\MonitorTarget.ps1 was not found.');
    }
    final report = MonitoringReport.fromJson(
      await NativeOrchestrator(
        projectRoot: root,
        historyRoot: _deploymentHistoryRoot,
        maxWorkers: 1,
      ).monitor([pc]),
    );
    if (report.pcs.isEmpty) {
      throw StateError('The scan returned no result for $pc.');
    }
    final refreshed = report.pcs.firstWhere(
      (candidate) => candidate.pc.toLowerCase() == pc.toLowerCase(),
      orElse: () => report.pcs.first,
    );
    if (mounted) {
      setState(() {
        _monitorResults = mergeMonitoringResults(_monitorResults, [refreshed]);
      });
    }
    return refreshed;
  }

  Widget _buildMonitoringDetailsContent(
    BuildContext dialogContext,
    MonitoringPcResult result, {
    required bool operationRunning,
    required String operationStatus,
    required VoidCallback onMonitor,
    required VoidCallback onUninstall,
    required VoidCallback onBackup,
    required VoidCallback onRestore,
    required VoidCallback onDeploy,
  }) {
    final intent = result.deploymentIntent;
    final ctsStatus = _monitoringComponentStatus(
      result,
      present: result.ctsDeployed,
      intended: true,
    );
    final audioStatus = _monitoringComponentStatus(
      result,
      present: result.audioConfigured,
      intended: intent?.audioRecall,
    );
    final displayStatus = _monitoringComponentStatus(
      result,
      present: result.displayConfigured,
      intended: intent?.displayRecall,
    );
    final shortcutsIntended = intent?.desktopShortcuts;
    final logoutStatus = _monitoringComponentStatus(
      result,
      present: result.logoutShortcut,
      intended: shortcutsIntended,
    );
    final rebootStatus = _monitoringComponentStatus(
      result,
      present: result.rebootShortcut,
      intended: shortcutsIntended,
    );
    final bgInfoStatus = _monitoringComponentStatus(
      result,
      present: result.bgInfoDeployed,
      intended: intent?.bgInfoInstall,
    );
    final audioModuleStatus = _monitoringComponentStatus(
      result,
      present: result.audioDeviceCmdletsVersions.isNotEmpty,
      intended: intent?.audioRecall,
    );
    final displayModuleStatus = _monitoringComponentStatus(
      result,
      present: result.displayConfigVersions.isNotEmpty,
      intended: intent?.displayRecall,
    );
    final bgInfoDetail = bgInfoStatus == MonitoringComponentStatus.unknown
        ? 'Live details unavailable.'
        : bgInfoStatus == MonitoringComponentStatus.notDeployed
        ? 'Not requested by the latest deployment.'
        : 'EXE ${_yesNo(result.bgInfoExecutable)} · profile ${_yesNo(result.bgInfoProfile)} · background ${_yesNo(result.bgInfoBackground)} · startup ${_yesNo(result.bgInfoStartup)}${result.bgInfoStartupMethod.isEmpty ? '' : ' (${result.bgInfoStartupMethod})'}';
    final wallpaperOverlayStatus = _monitoringComponentStatus(
      result,
      present: result.wallpaperOverlayDeployed,
      intended: intent?.wallpaperOverlayInstall ?? false,
    );
    final wallpaperOverlayDetail =
        wallpaperOverlayStatus == MonitoringComponentStatus.unknown
        ? 'Live details unavailable.'
        : wallpaperOverlayStatus == MonitoringComponentStatus.notDeployed &&
              !result.wallpaperOverlayRenderer
        ? 'Not requested by the latest deployment.'
        : 'Renderer ${_yesNo(result.wallpaperOverlayRenderer)} · layout ${_yesNo(result.wallpaperOverlayConfig)} · background ${_yesNo(result.wallpaperOverlayBackground)} · startup ${_yesNo(result.wallpaperOverlayStartup)}${result.wallpaperOverlayStartupMethod.isEmpty ? '' : ' (${result.wallpaperOverlayStartupMethod})'}';
    final buttonAction = operationRunning ? null : onMonitor;

    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Text(
          'Last scanned: ${result.scannedAt.isEmpty ? 'Not available' : result.scannedAt}',
          key: const Key('monitoringDetailLastScannedText'),
          style: Theme.of(dialogContext).textTheme.bodySmall,
        ),
        const SizedBox(height: 4),
        Text(
          'Last recorded deployment: ${intent?.recordedAt.isNotEmpty == true ? intent!.recordedAt : 'Not available'}',
          style: Theme.of(dialogContext).textTheme.bodySmall,
        ),
        const SizedBox(height: 4),
        Text(
          'Last recorded backup: ${result.backupRecordedAt.isEmpty ? 'Not available' : result.backupRecordedAt}',
          key: const Key('lastRecordedBackupText'),
          style: Theme.of(dialogContext).textTheme.bodySmall,
        ),
        if (result.isUninstalled) ...[
          const SizedBox(height: 4),
          Text(
            'Uninstall recorded: ${result.uninstallRecordedAt}',
            style: Theme.of(dialogContext).textTheme.bodySmall,
          ),
        ],
        const SizedBox(height: 18),
        Text(
          'Operations',
          style: Theme.of(dialogContext).textTheme.titleMedium,
        ),
        const SizedBox(height: 8),
        Wrap(
          spacing: 8,
          runSpacing: 8,
          children: [
            OutlinedButton.icon(
              key: const Key('monitoringDetailMonitorButton'),
              onPressed: buttonAction,
              icon: const Icon(Icons.refresh, size: 19),
              label: const Text('Scan'),
            ),
            OutlinedButton.icon(
              key: const Key('monitoringDetailUninstallButton'),
              onPressed: operationRunning ? null : onUninstall,
              icon: const Icon(Icons.delete_outline, size: 19),
              label: const Text('Uninstall'),
            ),
            OutlinedButton.icon(
              key: const Key('monitoringDetailBackupButton'),
              onPressed: operationRunning ? null : onBackup,
              icon: const Icon(Icons.backup_outlined, size: 19),
              label: const Text('Backup'),
            ),
            OutlinedButton.icon(
              key: const Key('monitoringDetailRestoreButton'),
              onPressed: operationRunning ? null : onRestore,
              icon: const Icon(Icons.settings_backup_restore_rounded, size: 19),
              label: const Text('Restore config'),
            ),
            FilledButton.icon(
              key: const Key('monitoringDetailDeployButton'),
              onPressed: operationRunning ? null : onDeploy,
              icon: const Icon(Icons.rocket_launch_rounded, size: 19),
              label: const Text('Deploy'),
            ),
          ],
        ),
        if (operationStatus.isNotEmpty) ...[
          const SizedBox(height: 10),
          Row(
            children: [
              if (operationRunning) ...[
                const SizedBox.square(
                  dimension: 16,
                  child: CircularProgressIndicator(strokeWidth: 2),
                ),
                const SizedBox(width: 8),
              ],
              Expanded(
                child: Text(
                  operationStatus,
                  key: const Key('monitoringDetailOperationStatus'),
                  style: Theme.of(dialogContext).textTheme.bodySmall,
                ),
              ),
            ],
          ),
        ],
        const SizedBox(height: 18),
        Wrap(
          spacing: 12,
          runSpacing: 10,
          children: [
            _buildMonitorCheck('CTS deployment', ctsStatus),
            _buildMonitorCheck(
              'Audio configuration',
              audioStatus,
              onTap: audioStatus == MonitoringComponentStatus.present
                  ? () => _showAudioConfiguration(result.pc)
                  : null,
              onHelp: audioStatus == MonitoringComponentStatus.missing
                  ? () => _showMissingAvConfigurationHelp(
                      dialogContext,
                      'Audio configuration',
                    )
                  : null,
              buttonKey: const Key('audioConfigurationDetailsButton'),
              helpButtonKey: const Key('audioConfigurationHelpButton'),
            ),
            _buildMonitorCheck(
              'Display configuration',
              displayStatus,
              onTap: displayStatus == MonitoringComponentStatus.present
                  ? () => _showDisplayConfiguration(result)
                  : null,
              onHelp: displayStatus == MonitoringComponentStatus.missing
                  ? () => _showMissingAvConfigurationHelp(
                      dialogContext,
                      'Display configuration',
                    )
                  : null,
              buttonKey: const Key('displayConfigurationDetailsButton'),
              helpButtonKey: const Key('displayConfigurationHelpButton'),
            ),
            _buildMonitorCheck('Log Out.lnk', logoutStatus),
            _buildMonitorCheck('Reboot.lnk', rebootStatus),
            _buildMonitorCheck(
              'BGInfo deployment',
              bgInfoStatus,
              detail: bgInfoDetail,
            ),
            _buildMonitorCheck(
              'Wallpaper Overlay deployment',
              wallpaperOverlayStatus,
              detail: wallpaperOverlayDetail,
            ),
            _buildMonitorVersions(
              'AudioDeviceCmdlets',
              audioModuleStatus,
              result.audioDeviceCmdletsVersions,
              pin: _pinnedModules?.audioDeviceCmdlets,
            ),
            _buildMonitorVersions(
              'DisplayConfig',
              displayModuleStatus,
              result.displayConfigVersions,
              pin: _pinnedModules?.displayConfig,
            ),
          ],
        ),
      ],
    );
  }

  String _yesNo(bool value) => value ? 'yes' : 'no';

  Future<void> _showMissingAvConfigurationHelp(
    BuildContext dialogContext,
    String configurationName,
  ) {
    return showDialog<void>(
      context: dialogContext,
      builder: (context) => AlertDialog(
        title: Text('$configurationName help'),
        content: const SizedBox(
          width: 420,
          child: SelectableText(missingAvConfigurationHelp),
        ),
        actions: [
          FilledButton(
            onPressed: () => Navigator.of(context).pop(),
            child: const Text('Close'),
          ),
        ],
      ),
    );
  }

  Future<void> _showAudioConfiguration(String pc) {
    return showDialog<void>(
      context: context,
      builder: (context) => AudioConfigurationDialog(
        pc: pc,
        gateway: const FileAudioConfigurationGateway(),
      ),
    );
  }

  Future<void> _showDisplayConfiguration(MonitoringPcResult result) {
    return showDialog<void>(
      context: context,
      builder: (context) => DisplayConfigurationPage(
        pc: result.pc,
        configuration: result.displayConfiguration,
        error: result.displayConfigurationError,
        asDialog: true,
        loader:
            result.displayConfiguration == null &&
                result.displayConfigurationError.isEmpty
            ? () => _reloadDisplayConfiguration(result.pc)
            : null,
      ),
    );
  }

  Future<DisplayConfigurationLoadResult> _reloadDisplayConfiguration(
    String pc,
  ) async {
    final root = _projectRootController.text.trim();
    final script = File(_join(root, 'utility_scripts\\MonitorTarget.ps1'));
    if (!script.existsSync()) {
      return const DisplayConfigurationLoadResult(
        configuration: null,
        error: 'utility_scripts\\MonitorTarget.ps1 was not found.',
      );
    }

    final report = MonitoringReport.fromJson(
      await NativeOrchestrator(
        projectRoot: root,
        historyRoot: _deploymentHistoryRoot,
        maxWorkers: 1,
      ).monitor([pc]),
    );
    final refreshed = report.pcs.firstWhere(
      (candidate) => candidate.pc.toLowerCase() == pc.toLowerCase(),
      orElse: () => report.pcs.first,
    );
    if (mounted) {
      setState(() {
        _monitorResults = _monitorResults
            .map(
              (candidate) => candidate.pc.toLowerCase() == pc.toLowerCase()
                  ? refreshed
                  : candidate,
            )
            .toList();
      });
    }
    final fallbackError = refreshed.error.isNotEmpty
        ? refreshed.error
        : 'The target reported a saved profile, but the scan returned no display details. Run Scan again with the current utility scripts.';
    return DisplayConfigurationLoadResult(
      configuration: refreshed.displayConfiguration,
      error: refreshed.displayConfigurationError.isNotEmpty
          ? refreshed.displayConfigurationError
          : refreshed.displayConfiguration == null
          ? fallbackError
          : '',
    );
  }

  Widget _buildMonitorCheck(
    String label,
    MonitoringComponentStatus status, {
    String? detail,
    VoidCallback? onTap,
    VoidCallback? onHelp,
    Key? buttonKey,
    Key? helpButtonKey,
  }) {
    final color = _monitoringStatusColor(status);
    final contents = Container(
      width: 285,
      padding: const EdgeInsets.all(10),
      decoration: BoxDecoration(
        border: Border.all(color: color.withValues(alpha: 0.55)),
        borderRadius: BorderRadius.circular(8),
      ),
      child: Row(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Icon(_monitoringStatusIcon(status), color: color),
          const SizedBox(width: 8),
          Expanded(
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  label,
                  style: const TextStyle(fontWeight: FontWeight.w600),
                ),
                Text(_monitoringStatusLabel(status)),
                if (detail != null)
                  Text(detail, style: Theme.of(context).textTheme.bodySmall),
              ],
            ),
          ),
          if (onHelp != null)
            IconButton(
              key: helpButtonKey,
              tooltip: '$label help',
              onPressed: onHelp,
              visualDensity: VisualDensity.compact,
              icon: const Icon(Icons.help_outline_rounded),
            )
          else if (onTap != null)
            const Icon(Icons.chevron_right_rounded),
        ],
      ),
    );
    if (onTap == null) return contents;
    return Semantics(
      button: true,
      label: '$label. ${_monitoringStatusLabel(status)}. Open details.',
      child: InkWell(
        key: buttonKey,
        borderRadius: BorderRadius.circular(8),
        onTap: onTap,
        child: contents,
      ),
    );
  }

  Widget _buildMonitorVersions(
    String module,
    MonitoringComponentStatus status,
    List<String> versions, {
    String? pin,
  }) {
    // Installed but not exactly the pinned version: shown as a warning with
    // its own icon and text, not by color alone.
    final notPinned =
        status == MonitoringComponentStatus.present &&
        pin != null &&
        !isAtPinnedVersion(versions, pin);
    final color = notPinned
        ? _severityColor('warning')
        : _monitoringStatusColor(status);
    return Container(
      width: 285,
      padding: const EdgeInsets.all(10),
      decoration: BoxDecoration(
        border: Border.all(color: color.withValues(alpha: 0.55)),
        borderRadius: BorderRadius.circular(8),
      ),
      child: Row(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Icon(
            notPinned
                ? Icons.warning_amber_rounded
                : _monitoringStatusIcon(status),
            color: color,
          ),
          const SizedBox(width: 8),
          Expanded(
            child: Column(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  module,
                  style: const TextStyle(fontWeight: FontWeight.w600),
                ),
                Text(
                  status == MonitoringComponentStatus.present
                      ? versions.join(', ')
                      : _monitoringStatusLabel(status),
                ),
                if (notPinned)
                  Text(
                    'Not pinned version: expected $pin only',
                    key: Key('notPinnedVersion-$module'),
                    style: TextStyle(color: color, fontWeight: FontWeight.w600),
                  ),
              ],
            ),
          ),
        ],
      ),
    );
  }

  Color _monitoringStatusColor(MonitoringComponentStatus status) {
    final dark = Theme.of(context).brightness == Brightness.dark;
    return switch (status) {
      MonitoringComponentStatus.present =>
        dark ? const Color(0xff6dd58c) : const Color(0xff146c2e),
      MonitoringComponentStatus.missing =>
        dark ? const Color(0xffffb4ab) : const Color(0xffb3261e),
      MonitoringComponentStatus.notDeployed =>
        dark ? const Color(0xffc4c7c5) : const Color(0xff5f6368),
      MonitoringComponentStatus.unknown =>
        dark ? const Color(0xffa8c7fa) : const Color(0xff0b57d0),
    };
  }

  IconData _monitoringStatusIcon(MonitoringComponentStatus status) {
    return switch (status) {
      MonitoringComponentStatus.present => Icons.check_circle,
      MonitoringComponentStatus.missing => Icons.cancel,
      MonitoringComponentStatus.notDeployed => Icons.block,
      MonitoringComponentStatus.unknown => Icons.help_outline,
    };
  }

  String _monitoringStatusLabel(MonitoringComponentStatus status) {
    return switch (status) {
      MonitoringComponentStatus.present => 'Present',
      MonitoringComponentStatus.missing => 'Missing',
      MonitoringComponentStatus.notDeployed => 'Not Deployed',
      MonitoringComponentStatus.unknown => 'Unknown',
    };
  }

  Future<void> _showSettingsDialog() async {
    await showDialog<void>(
      context: context,
      builder: (dialogContext) => StatefulBuilder(
        builder: (dialogContext, setDialogState) => AlertDialog(
          title: const Row(
            children: [
              Icon(Icons.settings_outlined),
              SizedBox(width: 10),
              Text('Settings'),
            ],
          ),
          content: SizedBox(
            width: 650,
            child: SingleChildScrollView(
              child: _buildRuntimeCard(setSettingsDialogState: setDialogState),
            ),
          ),
          actions: [
            FilledButton(
              onPressed: () => Navigator.of(dialogContext).pop(),
              child: const Text('Done'),
            ),
          ],
        ),
      ),
    );
    if (mounted) setState(() => _logStorageRevision++);
  }

  Future<void> _showSettingsHelp(String title, String message) {
    return showDialog<void>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Text(title),
        content: SelectableText(message),
        actions: [
          FilledButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('Close'),
          ),
        ],
      ),
    );
  }

  Widget _buildRuntimeCard({StateSetter? setSettingsDialogState}) {
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _buildSectionHeading(
              icon: Icons.tune_rounded,
              title: 'Runtime',
              description: 'Application files and deployment concurrency.',
            ),
            const SizedBox(height: 20),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('projectRootField'),
                    controller: _projectRootController,
                    enabled: !_controlsLocked,
                    onChanged: (_) => _scheduleSettingsSave(),
                    decoration: const InputDecoration(
                      labelText: 'Application files',
                      hintText: r'C:\path\to\the installed application',
                      border: OutlineInputBorder(),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                IconButton(
                  key: const Key('applicationFilesHelpButton'),
                  tooltip: 'Application files help',
                  onPressed: () => _showSettingsHelp(
                    'Application files',
                    applicationFilesHelp,
                  ),
                  icon: const Icon(Icons.help_outline),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('defaultTargetsFileField'),
                    controller: _targetsFilePathController,
                    enabled: !_controlsLocked,
                    readOnly: true,
                    onTap: _controlsLocked ? null : _selectTargetsFile,
                    decoration: InputDecoration(
                      labelText: 'Default target file',
                      hintText: 'Select a plain-text target file',
                      border: const OutlineInputBorder(),
                      suffixIcon: IconButton(
                        key: const Key('settingsTargetsFilePickerButton'),
                        tooltip: 'Select target file',
                        onPressed: _controlsLocked ? null : _selectTargetsFile,
                        icon: const Icon(Icons.folder_open),
                      ),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                IconButton(
                  key: const Key('targetFileHelpButton'),
                  tooltip: 'Target file format help',
                  onPressed: _showTargetFileDialog,
                  icon: const Icon(Icons.help_outline),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('deploymentHistoryFolderField'),
                    controller: _deploymentHistoryFolderController,
                    enabled: !_controlsLocked,
                    onChanged: (_) => _scheduleSettingsSave(),
                    decoration: InputDecoration(
                      labelText: 'Deployment history folder',
                      hintText: r'\\server\share\CTS history',
                      border: const OutlineInputBorder(),
                      suffixIcon: IconButton(
                        key: const Key('deploymentHistoryFolderPickerButton'),
                        tooltip: 'Select deployment history folder',
                        onPressed: _controlsLocked
                            ? null
                            : _selectDeploymentHistoryFolder,
                        icon: const Icon(Icons.folder_open),
                      ),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                IconButton(
                  key: const Key('deploymentHistoryFolderHelpButton'),
                  tooltip: 'Deployment history folder help',
                  onPressed: () => _showSettingsHelp(
                    'Deployment history folder',
                    deploymentHistoryFolderHelp,
                  ),
                  icon: const Icon(Icons.help_outline),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('backupFolderField'),
                    controller: _backupFolderController,
                    enabled: !_controlsLocked,
                    readOnly: true,
                    onTap: _controlsLocked ? null : _selectBackupFolder,
                    decoration: InputDecoration(
                      labelText: 'Configuration backup folder',
                      hintText: 'Select a folder for per-PC backup history',
                      border: const OutlineInputBorder(),
                      suffixIcon: IconButton(
                        key: const Key('backupFolderPickerButton'),
                        tooltip: 'Select configuration backup folder',
                        onPressed: _controlsLocked ? null : _selectBackupFolder,
                        icon: const Icon(Icons.folder_open),
                      ),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                IconButton(
                  key: const Key('backupFolderHelpButton'),
                  tooltip: 'Configuration backup folder help',
                  onPressed: () => _showSettingsHelp(
                    'Configuration backup folder',
                    configurationBackupFolderHelp,
                  ),
                  icon: const Icon(Icons.help_outline),
                ),
              ],
            ),
            const SizedBox(height: 16),
            Text(
              'Deployment options',
              style: Theme.of(context).textTheme.titleMedium,
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('bgInfoFolderField'),
                    controller: _bgInfoFolderController,
                    enabled: !_controlsLocked,
                    readOnly: true,
                    onTap: _controlsLocked ? null : _selectBgInfoFolder,
                    decoration: InputDecoration(
                      labelText: 'BGInfo folder',
                      hintText: 'Select a folder',
                      border: const OutlineInputBorder(),
                      suffixIcon: IconButton(
                        key: const Key('bgInfoFolderPickerButton'),
                        tooltip: 'Select BGInfo folder',
                        onPressed: _controlsLocked ? null : _selectBgInfoFolder,
                        icon: const Icon(Icons.folder_open),
                      ),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                Tooltip(
                  message: 'BGInfo folder help',
                  child: IconButton(
                    key: const Key('bgInfoHelpButton'),
                    onPressed: _showBgInfoFolderDialog,
                    icon: const Icon(Icons.help_outline),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('wallpaperOverlayFolderField'),
                    controller: _wallpaperOverlayFolderController,
                    enabled: !_controlsLocked,
                    readOnly: true,
                    onTap: _controlsLocked
                        ? null
                        : _selectWallpaperOverlayFolder,
                    decoration: InputDecoration(
                      labelText: 'Wallpaper overlay folder',
                      hintText: 'Select a folder or open the designer',
                      border: const OutlineInputBorder(),
                      suffixIcon: IconButton(
                        key: const Key('wallpaperOverlayFolderPickerButton'),
                        tooltip: 'Select wallpaper overlay folder',
                        onPressed: _controlsLocked
                            ? null
                            : _selectWallpaperOverlayFolder,
                        icon: const Icon(Icons.folder_open),
                      ),
                    ),
                  ),
                ),
                const SizedBox(width: 8),
                Tooltip(
                  message: 'Open wallpaper designer',
                  child: IconButton(
                    key: const Key('wallpaperDesignerButton'),
                    onPressed: _controlsLocked ? null : _openWallpaperDesigner,
                    icon: const Icon(Icons.design_services_outlined),
                  ),
                ),
                Tooltip(
                  message: 'Wallpaper overlay folder help',
                  child: IconButton(
                    key: const Key('wallpaperOverlayHelpButton'),
                    onPressed: _showWallpaperOverlayFolderDialog,
                    icon: const Icon(Icons.help_outline),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            TextField(
              key: const Key('workersField'),
              controller: _workersController,
              enabled: !_controlsLocked,
              keyboardType: TextInputType.number,
              onChanged: (_) => _scheduleSettingsSave(),
              decoration: const InputDecoration(
                labelText: 'Maximum concurrent targets',
                helperText:
                    'From 1 to $maxWorkerLimit. Each target runs its own PowerShell process.',
                border: OutlineInputBorder(),
              ),
            ),
            const SizedBox(height: 20),
            const Divider(),
            const SizedBox(height: 12),
            Text('Beta', style: Theme.of(context).textTheme.titleMedium),
            SwitchListTile(
              key: const Key('entraIdEnabledSwitch'),
              contentPadding: EdgeInsets.zero,
              title: const Text('Entra ID target source'),
              subtitle: const Text(
                'Adds an “Entra ID (Beta)” target source that reads device '
                'members of an Entra ID group from Microsoft Graph. Requires '
                'the Microsoft.Graph.Authentication PowerShell module, which '
                'the app does not install. While enabled and in use, this is '
                'the only connection the app makes besides update checks.',
              ),
              value: _entraIdEnabled,
              onChanged: _controlsLocked
                  ? null
                  : (value) {
                      setState(() {
                        _entraIdEnabled = value;
                        if (!value && _targetSource == TargetSource.entraId) {
                          _targetSource = TargetSource.file;
                        }
                      });
                      setSettingsDialogState?.call(() {});
                      _scheduleSettingsSave();
                    },
            ),
            const SizedBox(height: 12),
            const Divider(),
            const SizedBox(height: 12),
            Text(
              'Log retention',
              style: Theme.of(context).textTheme.titleMedium,
            ),
            const SizedBox(height: 4),
            Text(
              'Old logs are removed automatically when the app starts.',
              style: Theme.of(context).textTheme.bodySmall,
            ),
            const SizedBox(height: 12),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: DropdownButtonFormField<LogRetentionSetting>(
                    key: const Key('logRetentionUnitField'),
                    initialValue: _logRetentionSetting,
                    decoration: const InputDecoration(
                      labelText: 'Retain logs for',
                      border: OutlineInputBorder(),
                    ),
                    items: [
                      for (final value in LogRetentionSetting.values)
                        DropdownMenuItem(
                          value: value,
                          child: Text(value.label),
                        ),
                    ],
                    onChanged: _controlsLocked
                        ? null
                        : (value) {
                            if (value == null) return;
                            setState(() => _logRetentionSetting = value);
                            setSettingsDialogState?.call(() {});
                            _scheduleSettingsSave();
                          },
                  ),
                ),
                const SizedBox(width: 12),
                Expanded(
                  child: TextField(
                    key: const Key('logRetentionAmountField'),
                    controller: _logRetentionAmountController,
                    enabled:
                        !_controlsLocked &&
                        _logRetentionSetting != LogRetentionSetting.forever,
                    keyboardType: TextInputType.number,
                    inputFormatters: [FilteringTextInputFormatter.digitsOnly],
                    onChanged: (_) => _scheduleSettingsSave(),
                    decoration: const InputDecoration(
                      labelText: 'Amount',
                      hintText: '30',
                      helperText: 'Used for days, months, or years.',
                      border: OutlineInputBorder(),
                    ),
                  ),
                ),
              ],
            ),
          ],
        ),
      ),
    );
  }

  Widget _buildTargetsCard() {
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _buildSectionHeading(
              icon: Icons.dns_outlined,
              title: 'Targets',
              description: 'Choose the endpoints for both operations.',
            ),
            const SizedBox(height: 20),
            _buildTargetSourceSelector(),
            const SizedBox(height: 12),
            if (_targetSource == TargetSource.file)
              Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Container(
                    padding: const EdgeInsets.all(12),
                    decoration: BoxDecoration(
                      color: Theme.of(context).colorScheme.surfaceContainerHigh,
                      borderRadius: BorderRadius.circular(10),
                    ),
                    child: Row(
                      children: [
                        const Icon(Icons.description_outlined),
                        const SizedBox(width: 10),
                        Expanded(
                          child: Tooltip(
                            message: _selectedTargetsFile.path,
                            child: Text(
                              _selectedTargetsFile.path,
                              key: const Key('selectedTargetsFilePath'),
                              maxLines: 1,
                              overflow: TextOverflow.ellipsis,
                            ),
                          ),
                        ),
                        const SizedBox(width: 8),
                        OutlinedButton.icon(
                          key: const Key('chooseTargetsFileButton'),
                          onPressed: _controlsLocked || _isUpdatingTargetsFile
                              ? null
                              : _selectTargetsFile,
                          icon: const Icon(Icons.file_open_outlined),
                          label: const Text('Choose file'),
                        ),
                      ],
                    ),
                  ),
                  const SizedBox(height: 12),
                  TextField(
                    key: const Key('targetsFileEditor'),
                    controller: _targetsFileController,
                    enabled: !_controlsLocked && !_isUpdatingTargetsFile,
                    minLines: 7,
                    maxLines: 12,
                    decoration: const InputDecoration(
                      labelText: 'Target file preview and editor',
                      hintText: 'PC-001\nPC-002\nlocalhost',
                      helperText:
                          'One hostname per line. Changes require Save.',
                      alignLabelWithHint: true,
                      border: OutlineInputBorder(),
                    ),
                  ),
                  const SizedBox(height: 12),
                  Row(
                    mainAxisAlignment: MainAxisAlignment.end,
                    children: [
                      OutlinedButton.icon(
                        key: const Key('reloadTargetsButton'),
                        onPressed: _controlsLocked || _isUpdatingTargetsFile
                            ? null
                            : _loadTargetsFile,
                        icon: const Icon(Icons.refresh),
                        label: const Text('Reload'),
                      ),
                      const SizedBox(width: 8),
                      FilledButton.icon(
                        key: const Key('saveTargetsButton'),
                        onPressed: _controlsLocked || _isUpdatingTargetsFile
                            ? null
                            : _saveTargetsFile,
                        icon: const Icon(Icons.save_outlined),
                        label: const Text('Save'),
                      ),
                    ],
                  ),
                ],
              )
            else if (_targetSource == TargetSource.activeDirectory)
              _buildActiveDirectorySourcePanel()
            else if (_targetSource == TargetSource.entraId)
              _buildEntraSourcePanel()
            else
              TextField(
                key: const Key('directTargetsField'),
                controller: _targetsController,
                enabled: !_controlsLocked,
                onChanged: (_) => _scheduleSettingsSave(),
                minLines: 7,
                maxLines: 12,
                decoration: const InputDecoration(
                  labelText: 'Target PCs',
                  hintText: 'PC-001\nPC-002\nlocalhost',
                  helperText: 'Enter one hostname per line.',
                  alignLabelWithHint: true,
                  border: OutlineInputBorder(),
                ),
              ),
          ],
        ),
      ),
    );
  }

  Widget _buildTargetSourceSelector() {
    final segments = <ButtonSegment<TargetSource>>[
      const ButtonSegment(
        value: TargetSource.file,
        icon: Icon(Icons.description_outlined),
        label: Text('From file'),
      ),
      const ButtonSegment(
        value: TargetSource.direct,
        icon: Icon(Icons.edit_outlined),
        label: Text('Enter directly'),
      ),
      const ButtonSegment(
        value: TargetSource.activeDirectory,
        icon: Icon(Icons.account_tree_outlined),
        label: Text('AD OU'),
      ),
      if (_entraIdEnabled)
        const ButtonSegment(
          value: TargetSource.entraId,
          icon: Icon(Icons.cloud_outlined),
          label: Text('Entra ID (Beta)'),
        ),
    ];
    return LayoutBuilder(
      builder: (context, constraints) {
        // Stack the segments when they would not fit side by side, such as
        // in a narrow window or with large text.
        final needed =
            segments.length * 160 * MediaQuery.textScalerOf(context).scale(1);
        return SegmentedButton<TargetSource>(
          key: const Key('targetSourceSelector'),
          direction: constraints.maxWidth >= needed
              ? Axis.horizontal
              : Axis.vertical,
          segments: segments,
          selected: {_targetSource},
          onSelectionChanged: _controlsLocked
              ? null
              : (selection) {
                  setState(() => _targetSource = selection.first);
                  _scheduleSettingsSave();
                },
        );
      },
    );
  }

  Widget _buildSourceSummaryRow({
    required IconData icon,
    required String text,
    required Key textKey,
    required Widget action,
  }) {
    return Container(
      padding: const EdgeInsets.all(12),
      decoration: BoxDecoration(
        color: Theme.of(context).colorScheme.surfaceContainerHigh,
        borderRadius: BorderRadius.circular(10),
      ),
      child: Row(
        children: [
          ExcludeSemantics(child: Icon(icon)),
          const SizedBox(width: 10),
          Expanded(
            child: Tooltip(
              message: text,
              child: Text(
                text,
                key: textKey,
                maxLines: 2,
                overflow: TextOverflow.ellipsis,
              ),
            ),
          ),
          const SizedBox(width: 8),
          action,
        ],
      ),
    );
  }

  Widget _buildActiveDirectorySourcePanel() {
    final locked = _controlsLocked;
    final searchBase = _adQuery.searchBase;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        _buildSourceSummaryRow(
          icon: Icons.account_tree_outlined,
          text: searchBase.isEmpty ? 'No OU chosen' : searchBase,
          textKey: const Key('selectedAdOu'),
          action: OutlinedButton.icon(
            key: const Key('browseAdOuButton'),
            onPressed: locked ? null : _browseActiveDirectoryOu,
            icon: const Icon(Icons.folder_open_outlined),
            label: const Text('Browse…'),
          ),
        ),
        const SizedBox(height: 4),
        SwitchListTile(
          key: const Key('adIncludeSubOusSwitch'),
          contentPadding: EdgeInsets.zero,
          title: const Text('Include sub-OUs'),
          value: _adQuery.includeSubOus,
          onChanged: locked
              ? null
              : (value) {
                  setState(() {
                    _adQuery = _adQuery.copyWith(includeSubOus: value);
                    _directoryPreview = null;
                  });
                  _scheduleSettingsSave();
                },
        ),
        SwitchListTile(
          key: const Key('adSkipDisabledSwitch'),
          contentPadding: EdgeInsets.zero,
          title: const Text('Skip disabled computers'),
          value: _adQuery.skipDisabled,
          onChanged: locked
              ? null
              : (value) {
                  setState(() {
                    _adQuery = _adQuery.copyWith(skipDisabled: value);
                    _directoryPreview = null;
                  });
                  _scheduleSettingsSave();
                },
        ),
        const SizedBox(height: 8),
        TextField(
          key: const Key('adNameFilterField'),
          controller: _adNameFilterController,
          enabled: !locked,
          onChanged: (_) {
            if (_directoryPreview != null) {
              setState(() => _directoryPreview = null);
            }
            _scheduleSettingsSave();
          },
          decoration: const InputDecoration(
            labelText: 'Name filter (optional)',
            hintText: 'RM101-*',
            helperText: 'Use * as a wildcard. Leave empty for all computers.',
            border: OutlineInputBorder(),
          ),
        ),
        const SizedBox(height: 12),
        Text(
          'The OU is read again each time you deploy, scan, uninstall, back '
          'up, or restore, using your Windows sign-in.',
          style: Theme.of(context).textTheme.bodySmall,
        ),
        const SizedBox(height: 12),
        _buildDirectoryPreview(),
      ],
    );
  }

  Widget _buildEntraSourcePanel() {
    final group = _entraGroup;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        _buildSourceSummaryRow(
          icon: Icons.groups_outlined,
          text: group == null ? 'No group chosen' : group.name,
          textKey: const Key('selectedEntraGroup'),
          action: OutlinedButton.icon(
            key: const Key('chooseEntraGroupButton'),
            onPressed: _controlsLocked ? null : _chooseEntraGroup,
            icon: const Icon(Icons.search),
            label: const Text('Choose group…'),
          ),
        ),
        const SizedBox(height: 12),
        Text(
          'Beta. Device members of the group, including nested groups, are '
          'read from Microsoft Entra ID each time you run an operation. '
          'Devices must resolve by name and be reachable over WinRM and the '
          'admin share from this PC.',
          style: Theme.of(context).textTheme.bodySmall,
        ),
        const SizedBox(height: 12),
        _buildDirectoryPreview(),
      ],
    );
  }

  Widget _buildDirectoryPreview() {
    final theme = Theme.of(context);
    final preview = _directoryPreviewSource == _targetSource
        ? _directoryPreview
        : null;
    final String summary;
    if (_isQueryingDirectory) {
      summary = _targetSource == TargetSource.entraId
          ? 'Querying Entra ID… A Microsoft sign-in window may open.'
          : 'Querying Active Directory…';
    } else if (preview == null) {
      summary = 'Preview to see which PCs will be targeted.';
    } else if (!preview.ok) {
      summary = 'Error: ${preview.error}';
    } else {
      summary = 'Preview: ${preview.summary()}';
    }
    final canCopy =
        !_controlsLocked &&
        preview != null &&
        preview.ok &&
        preview.targets.isNotEmpty;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Semantics(
          container: true,
          liveRegion: true,
          label: summary,
          child: ExcludeSemantics(
            child: Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                if (_isQueryingDirectory)
                  const Padding(
                    padding: EdgeInsets.only(right: 10, top: 2),
                    child: SizedBox.square(
                      dimension: 16,
                      child: CircularProgressIndicator(strokeWidth: 2),
                    ),
                  )
                else if (preview != null && !preview.ok)
                  Padding(
                    padding: const EdgeInsets.only(right: 10),
                    child: Icon(
                      Icons.error_outline,
                      size: 20,
                      color: theme.colorScheme.error,
                    ),
                  ),
                Expanded(
                  child: SelectableText(
                    summary,
                    key: const Key('directoryPreviewSummary'),
                    style: preview != null && !preview.ok
                        ? TextStyle(color: theme.colorScheme.error)
                        : null,
                  ),
                ),
              ],
            ),
          ),
        ),
        if (preview != null && preview.ok && preview.targets.isNotEmpty) ...[
          const SizedBox(height: 8),
          Container(
            constraints: const BoxConstraints(maxHeight: 180),
            padding: const EdgeInsets.all(12),
            decoration: BoxDecoration(
              border: Border.all(color: theme.dividerColor),
              borderRadius: BorderRadius.circular(8),
            ),
            child: SingleChildScrollView(
              child: SelectableText(
                preview.targets.join('\n'),
                key: const Key('directoryPreviewList'),
              ),
            ),
          ),
        ],
        if (preview != null && preview.invalidNames.isNotEmpty) ...[
          const SizedBox(height: 8),
          Text(
            'Skipped names that are not valid hostnames: '
            '${preview.invalidNames.join(', ')}',
            style: theme.textTheme.bodySmall,
          ),
        ],
        const SizedBox(height: 12),
        Wrap(
          alignment: WrapAlignment.end,
          spacing: 8,
          runSpacing: 8,
          children: [
            OutlinedButton.icon(
              key: const Key('copyDirectoryTargetsButton'),
              onPressed: canCopy ? _copyDirectoryPreviewToFile : null,
              icon: const Icon(Icons.content_copy_outlined),
              label: const Text('Copy to targets file'),
            ),
            FilledButton.icon(
              key: const Key('previewDirectoryTargetsButton'),
              onPressed: _controlsLocked ? null : _previewDirectoryTargets,
              icon: const Icon(Icons.visibility_outlined),
              label: const Text('Preview'),
            ),
          ],
        ),
      ],
    );
  }

  Widget _buildFeaturesCard() {
    final shortcutsAvailable = _audioRecall && _displayRecall;
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _buildSectionHeading(
              icon: Icons.widgets_outlined,
              title: 'Features',
              description: 'Select the CTS components to install or update.',
            ),
            const SizedBox(height: 8),
            SwitchListTile(
              key: const Key('audioRecallSwitch'),
              contentPadding: EdgeInsets.zero,
              title: const Text('Audio recall'),
              value: _audioRecall,
              onChanged: _controlsLocked
                  ? null
                  : (value) {
                      setState(() {
                        _audioRecall = value;
                        if (!value || !_displayRecall) {
                          _addDesktopShortcuts = false;
                        }
                      });
                      _scheduleSettingsSave();
                    },
            ),
            SwitchListTile(
              key: const Key('displayRecallSwitch'),
              contentPadding: EdgeInsets.zero,
              title: const Text('Display recall'),
              value: _displayRecall,
              onChanged: _controlsLocked
                  ? null
                  : (value) {
                      setState(() {
                        _displayRecall = value;
                        if (!_audioRecall || !value) {
                          _addDesktopShortcuts = false;
                        }
                      });
                      _scheduleSettingsSave();
                    },
            ),
            SwitchListTile(
              key: const Key('bgInfoSwitch'),
              contentPadding: EdgeInsets.zero,
              title: const Text('Install BGInfo'),
              subtitle: const Text('Legacy. Turns off Wallpaper Overlay.'),
              value: _bgInfoInstall,
              onChanged: _controlsLocked ? null : _setBgInfoInstall,
            ),
            SwitchListTile(
              key: const Key('wallpaperOverlaySwitch'),
              contentPadding: EdgeInsets.zero,
              title: const Text('Install Wallpaper Overlay'),
              subtitle: const Text(
                'Built-in BGInfo replacement. Turns off BGInfo and removes it '
                'from targets.',
              ),
              value: _wallpaperOverlayInstall,
              onChanged: _controlsLocked ? null : _setWallpaperOverlayInstall,
            ),
            Tooltip(
              message: shortcutsAvailable
                  ? 'Creates desktop shortcuts for the enabled recall tools.'
                  : 'Enable both Audio recall and Display recall to enable desktop shortcuts.',
              child: SwitchListTile(
                key: const Key('shortcutsSwitch'),
                contentPadding: EdgeInsets.zero,
                title: const Text('Add desktop shortcuts'),
                subtitle: shortcutsAvailable
                    ? null
                    : const Text('Requires Audio recall and Display recall.'),
                value: shortcutsAvailable ? _addDesktopShortcuts : false,
                onChanged: _controlsLocked || !shortcutsAvailable
                    ? null
                    : (value) {
                        setState(() => _addDesktopShortcuts = value);
                        _scheduleSettingsSave();
                      },
              ),
            ),
          ],
        ),
      ),
    );
  }

  Widget _buildLogStorageCard() {
    return Card(
      key: const Key('logStorageCard'),
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            _buildSectionHeading(
              icon: Icons.article_outlined,
              title: 'Log storage',
              description:
                  'Browse, report on, export, or clear local operation logs.',
            ),
            const SizedBox(height: 12),
            LogManagementSection(
              key: ValueKey(_logStorageRevision),
              logDirectory: Directory(
                _join(_projectRootController.text.trim(), 'logs'),
              ),
              summaryReader: widget.logSummaryReader,
              enabled: !_controlsLocked,
              showHeading: false,
            ),
          ],
        ),
      ),
    );
  }

  Color _pcProgressColor(PcProgress progress) {
    final dark = Theme.of(context).brightness == Brightness.dark;
    return switch (progress) {
      PcProgress.queued =>
        dark ? const Color(0xffc4c7c5) : const Color(0xff5f6368),
      PcProgress.running =>
        dark ? const Color(0xff7dd3fc) : const Color(0xff075985),
      PcProgress.complete =>
        dark ? const Color(0xff6dd58c) : const Color(0xff146c2e),
      PcProgress.offline =>
        dark ? const Color(0xffa8c7fa) : const Color(0xff0b57d0),
      PcProgress.warning =>
        dark ? const Color(0xffffb95c) : const Color(0xff8a4a00),
      PcProgress.error || PcProgress.fatal =>
        dark ? const Color(0xffffb4ab) : const Color(0xffb3261e),
    };
  }

  IconData _pcProgressIcon(PcProgress progress) {
    return switch (progress) {
      PcProgress.queued => Icons.schedule,
      PcProgress.running => Icons.sync,
      PcProgress.complete => Icons.check_circle,
      PcProgress.offline => Icons.cloud_off,
      PcProgress.warning => Icons.warning_amber_rounded,
      PcProgress.error || PcProgress.fatal => Icons.error,
    };
  }

  String _pcProgressLabel(PcProgress progress) {
    return switch (progress) {
      PcProgress.queued => 'Queued',
      PcProgress.running => 'Running',
      PcProgress.complete => 'Complete',
      PcProgress.offline => 'Offline',
      PcProgress.warning => 'Warning',
      PcProgress.error => 'Error',
      PcProgress.fatal => 'Fatal',
    };
  }

  Widget _buildProgressIndicators() {
    if (_knownTargets.isEmpty) {
      return const Padding(
        padding: EdgeInsets.symmetric(vertical: 12),
        child: Text('Target progress will appear when deployment starts.'),
      );
    }
    final visibleTargets = _knownTargets
        .where((pc) => _matchesPcSearch(pc, _deploymentSearch))
        .toList();
    final progress = _finishedTargets.length / _knownTargets.length;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        LinearProgressIndicator(
          value: progress,
          minHeight: 8,
          borderRadius: BorderRadius.circular(999),
          semanticsLabel: 'Deployment progress',
          semanticsValue:
              '${_finishedTargets.length} of ${_knownTargets.length} targets finished',
        ),
        const SizedBox(height: 8),
        Text(
          '${_finishedTargets.length} of ${_knownTargets.length} targets finished',
          key: const Key('overallProgressText'),
        ),
        const SizedBox(height: 12),
        _buildPcSearchField(
          key: const Key('deploymentPcSearchField'),
          controller: _deploymentSearchController,
          label: 'Find a deployed PC',
          choices: _knownTargets,
          onChanged: (value) => setState(() => _deploymentSearch = value),
        ),
        const SizedBox(height: 12),
        if (visibleTargets.isEmpty)
          const Card(
            child: Padding(
              padding: EdgeInsets.all(20),
              child: Center(child: Text('No deployed PCs match this search.')),
            ),
          ),
        _buildLazyTileGrid(
          key: const Key('deploymentProgressGrid'),
          itemCount: visibleTargets.length,
          itemBuilder: (context, index) {
            final pc = visibleTargets[index];
            return Builder(
              builder: (context) {
                final pcProgress = _pcProgress[pc] ?? PcProgress.queued;
                final pcColor = _pcProgressColor(pcProgress);
                return Container(
                  key: Key('pcProgress-$pc'),
                  constraints: const BoxConstraints(minHeight: 80),
                  padding: const EdgeInsets.symmetric(
                    horizontal: 10,
                    vertical: 8,
                  ),
                  decoration: BoxDecoration(
                    color: pcColor.withValues(alpha: 0.12),
                    borderRadius: BorderRadius.circular(8),
                    border: Border.all(color: pcColor),
                  ),
                  child: Row(
                    children: [
                      if (pcProgress == PcProgress.running)
                        SizedBox(
                          width: 20,
                          height: 20,
                          child: CircularProgressIndicator(
                            strokeWidth: 2.5,
                            color: pcColor,
                            semanticsLabel: '$pc deployment is running',
                          ),
                        )
                      else
                        Icon(
                          _pcProgressIcon(pcProgress),
                          color: pcColor,
                          size: 20,
                        ),
                      const SizedBox(width: 6),
                      Expanded(
                        child: Semantics(
                          label:
                              '$pc. Deployment status: ${_pcProgressLabel(pcProgress)}.',
                          excludeSemantics: true,
                          child: Tooltip(
                            message: pc,
                            child: Column(
                              mainAxisAlignment: MainAxisAlignment.center,
                              crossAxisAlignment: CrossAxisAlignment.start,
                              children: [
                                Text(
                                  truncateComputerName(pc),
                                  maxLines: 1,
                                  overflow: TextOverflow.clip,
                                  style: const TextStyle(
                                    fontWeight: FontWeight.w600,
                                  ),
                                ),
                                if (pcProgress != PcProgress.running)
                                  Text(
                                    _pcProgressLabel(pcProgress),
                                    style: Theme.of(context)
                                        .textTheme
                                        .labelMedium
                                        ?.copyWith(color: pcColor),
                                  ),
                              ],
                            ),
                          ),
                        ),
                      ),
                      if (_finishedTargets.contains(pc) &&
                          !_controlsLocked) ...[
                        IconButton(
                          key: Key('viewLogButton-$pc'),
                          tooltip: 'View log for $pc',
                          constraints: const BoxConstraints.tightFor(
                            width: 40,
                            height: 40,
                          ),
                          padding: EdgeInsets.zero,
                          onPressed: () => _showDetailedLogModal(initialPc: pc),
                          icon: const Icon(Icons.article_outlined, size: 19),
                        ),
                        IconButton(
                          key: Key('retryPcButton-$pc'),
                          tooltip: 'Retry $pc',
                          constraints: const BoxConstraints.tightFor(
                            width: 40,
                            height: 40,
                          ),
                          padding: EdgeInsets.zero,
                          onPressed: () => _startPostDeploymentRetry(
                            target: pc,
                            refreshDeploymentArea: true,
                          ),
                          icon: const Icon(Icons.refresh, size: 19),
                        ),
                      ],
                    ],
                  ),
                );
              },
            );
          },
        ),
      ],
    );
  }

  /// A section title with a show/hide button. The button reports its state
  /// to assistive technology and keeps a 48 px target.
  Widget _buildCollapsibleHeading({
    required Key toggleKey,
    required String title,
    required bool expanded,
    required VoidCallback onToggle,
    TextStyle? style,
  }) {
    return Row(
      children: [
        Expanded(
          child: Semantics(
            header: true,
            child: Text(
              title,
              style: style ?? Theme.of(context).textTheme.titleMedium,
            ),
          ),
        ),
        _buildCollapseToggle(
          key: toggleKey,
          title: title,
          expanded: expanded,
          onToggle: onToggle,
        ),
      ],
    );
  }

  Widget _buildCollapseToggle({
    required Key key,
    required String title,
    required bool expanded,
    required VoidCallback onToggle,
  }) {
    return Semantics(
      expanded: expanded,
      child: IconButton(
        key: key,
        tooltip: expanded ? 'Hide $title' : 'Show $title',
        constraints: const BoxConstraints(minWidth: 48, minHeight: 48),
        onPressed: onToggle,
        icon: Icon(expanded ? Icons.expand_less : Icons.expand_more),
      ),
    );
  }

  String _monitoringSummaryText(_MonitoringView view) {
    final counts = view.filterCounts;
    return [
      '${_monitorResults.length} PC(s)',
      '${counts[MonitoringFilter.healthy] ?? 0} healthy',
      '${counts[MonitoringFilter.failedChecks] ?? 0} with failed checks',
      '${counts[MonitoringFilter.offline] ?? 0} offline',
    ].join(' · ');
  }

  String _deploymentSummaryText() {
    if (_knownTargets.isEmpty) return 'No deployment results yet.';
    final counts = <PcProgress, int>{};
    for (final pc in _knownTargets) {
      final progress = _pcProgress[pc] ?? PcProgress.queued;
      counts[progress] = (counts[progress] ?? 0) + 1;
    }
    final parts = [
      '${_knownTargets.length} PC(s)',
      for (final progress in PcProgress.values)
        if ((counts[progress] ?? 0) > 0)
          '${counts[progress]} ${_pcProgressLabel(progress).toLowerCase()}',
    ];
    return parts.join(' · ');
  }

  static const int _tileGridColumns = 4;
  static const int _inlineTileGridRows = 8;
  static const double _tileGridSpacing = 10;

  /// Lays tiles out four to a row. Short lists render inline; long lists
  /// (hundreds of PCs) render in a scrollable panel that builds only the
  /// visible rows, so a large run doesn't build every tile on every update.
  Widget _buildLazyTileGrid({
    required Key key,
    required int itemCount,
    required IndexedWidgetBuilder itemBuilder,
  }) {
    final rowCount = (itemCount + _tileGridColumns - 1) ~/ _tileGridColumns;
    Widget buildRow(BuildContext context, int row) {
      final start = row * _tileGridColumns;
      return Padding(
        padding: EdgeInsets.only(
          bottom: row == rowCount - 1 ? 0 : _tileGridSpacing,
        ),
        child: Row(
          crossAxisAlignment: CrossAxisAlignment.start,
          children: [
            for (var column = 0; column < _tileGridColumns; column++) ...[
              if (column > 0) const SizedBox(width: _tileGridSpacing),
              Expanded(
                child: start + column < itemCount
                    ? itemBuilder(context, start + column)
                    : const SizedBox.shrink(),
              ),
            ],
          ],
        ),
      );
    }

    if (rowCount <= _inlineTileGridRows) {
      return Column(
        key: key,
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          for (var row = 0; row < rowCount; row++) buildRow(context, row),
        ],
      );
    }
    final scale = MediaQuery.textScalerOf(context).scale(1).clamp(1.0, 2.0);
    final controller = _tileGridScrollControllers.putIfAbsent(
      key,
      ScrollController.new,
    );
    return SizedBox(
      key: key,
      height: 560 * scale,
      child: Scrollbar(
        controller: controller,
        thumbVisibility: true,
        child: ListView.builder(
          controller: controller,
          padding: const EdgeInsets.only(right: 14),
          itemCount: rowCount,
          itemBuilder: buildRow,
        ),
      ),
    );
  }

  Widget _buildRunCard() {
    final monitoringProgress = _monitorTargets.isEmpty
        ? 0.0
        : _monitorCompletedTargets.length / _monitorTargets.length;
    return Card(
      child: Padding(
        padding: const EdgeInsets.all(20),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            LayoutBuilder(
              builder: (context, constraints) {
                final summary = Column(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    _buildSectionHeading(
                      icon: Icons.rocket_launch_outlined,
                      title: 'Operations',
                      description: 'Start one operation at a time using the configuration above.',
                    ),
                    const SizedBox(height: 14),
                    _buildOperationStatus(
                      icon: Icons.history_rounded,
                      label: 'Last action',
                      status: _lastActionStatus,
                      statusKey: const Key('statusText'),
                    ),
                  ],
                );
                final actions = _buildOperationActions();
                final textScale = MediaQuery.textScalerOf(context).scale(1);
                if (constraints.maxWidth < 650 * textScale.clamp(1, 1.5)) {
                  return Column(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      summary,
                      const SizedBox(height: 14),
                      Align(alignment: Alignment.centerRight, child: actions),
                    ],
                  );
                }
                return Row(
                  crossAxisAlignment: CrossAxisAlignment.start,
                  children: [
                    Expanded(child: summary),
                    const SizedBox(width: 16),
                    actions,
                  ],
                );
              },
            ),
            if (_isMonitoring) ...[
              const SizedBox(height: 16),
              LinearProgressIndicator(
                value: monitoringProgress,
                minHeight: 8,
                borderRadius: BorderRadius.circular(999),
                semanticsLabel: 'Scan progress',
                semanticsValue:
                    '${_monitorCompletedTargets.length} of ${_monitorTargets.length} targets scanned',
              ),
              const SizedBox(height: 8),
              Text(
                '${_monitorCompletedTargets.length} of ${_monitorTargets.length} targets scanned',
                key: const Key('monitoringProgressText'),
              ),
            ],
            if (_isBackingUp || _isRestoring) ...[
              const SizedBox(height: 16),
              _buildConfigurationOperationProgress(),
            ],
            const SizedBox(height: 16),
            const Divider(),
            const SizedBox(height: 12),
            _buildCollapsibleHeading(
              toggleKey: const Key('deploymentResultsToggle'),
              title: 'Deployment progress',
              expanded: _deploymentResultsExpanded,
              onToggle: () => setState(
                () => _deploymentResultsExpanded = !_deploymentResultsExpanded,
              ),
            ),
            const SizedBox(height: 8),
            if (_deploymentResultsExpanded)
              _buildProgressIndicators()
            else
              Text(
                _deploymentSummaryText(),
                key: const Key('deploymentResultsSummary'),
              ),
            const SizedBox(height: 12),
            Align(
              alignment: Alignment.centerRight,
              child: OutlinedButton.icon(
                key: const Key('openDetailedLogButton'),
                onPressed: _log.isEmpty && _detailedLogPath == null
                    ? null
                    : _showDetailedLogModal,
                icon: const Icon(Icons.article_outlined),
                label: const Text('Open detailed log'),
              ),
            ),
          ],
        ),
      ),
    );
  }

  Widget _buildConfigurationOperationProgress() {
    final isBackup = _isBackingUp;
    final completed = isBackup
        ? _backupProgressCompleted
        : _restoreProgressCompleted;
    final total = isBackup ? _backupProgressTotal : _restoreProgressTotal;
    final operation = isBackup ? 'Backup' : 'Restore';
    final progress = total == 0 ? null : completed / total;

    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        LinearProgressIndicator(
          key: Key('${operation.toLowerCase()}ProgressBar'),
          value: progress,
          minHeight: 8,
          borderRadius: BorderRadius.circular(999),
          semanticsLabel: '$operation progress',
          semanticsValue:
              '$completed of $total targets $_configurationProgressVerb',
        ),
        const SizedBox(height: 8),
        Text(
          '$completed of $total targets $_configurationProgressVerb',
          key: Key('${operation.toLowerCase()}ProgressText'),
        ),
      ],
    );
  }

  Widget _buildOperationStatus({
    required IconData icon,
    required String label,
    required String status,
    Key? statusKey,
  }) {
    return Semantics(
      container: true,
      liveRegion: true,
      label: '$label status: $status',
      child: ExcludeSemantics(
        child: Row(
          children: [
            Icon(icon, size: 18, color: Theme.of(context).colorScheme.primary),
            const SizedBox(width: 8),
            Expanded(
              child: Text.rich(
                TextSpan(
                  children: [
                    TextSpan(
                      text: '$label: ',
                      style: const TextStyle(fontWeight: FontWeight.w600),
                    ),
                    TextSpan(text: status),
                  ],
                ),
                key: statusKey,
              ),
            ),
          ],
        ),
      ),
    );
  }

  Widget _buildOperationActions() {
    if (_isRunning) {
      return OutlinedButton.icon(
        key: const Key('stopButton'),
        onPressed: _stopDeployment,
        icon: const Icon(Icons.stop),
        label: const Text('Stop deployment'),
      );
    }
    if (_isMonitoring) {
      return OutlinedButton.icon(
        key: const Key('stopMonitoringButton'),
        onPressed: _stopMonitoring,
        icon: const Icon(Icons.stop),
        label: const Text('Stop scan'),
      );
    }
    if (_isUninstalling) {
      return OutlinedButton.icon(
        key: const Key('stopUninstallButton'),
        onPressed: _stopUninstall,
        icon: const Icon(Icons.stop),
        label: const Text('Stop uninstall'),
      );
    }
    if (_isBackingUp || _isRestoring) {
      return OutlinedButton.icon(
        key: const Key('stopConfigurationOperationButton'),
        onPressed: _configurationStopRequested
            ? null
            : _stopConfigurationOperation,
        icon: _configurationStopRequested
            ? const SizedBox.square(
                dimension: 18,
                child: CircularProgressIndicator(strokeWidth: 2),
              )
            : const Icon(Icons.stop),
        label: Text(
          _configurationStopRequested
              ? 'Stopping…'
              : _isBackingUp
              ? 'Stop backup'
              : 'Stop restore',
        ),
      );
    }
    return ConstrainedBox(
      constraints: const BoxConstraints(maxWidth: 520),
      child: Wrap(
        spacing: 8,
        runSpacing: 8,
        alignment: WrapAlignment.end,
        children: [
          OutlinedButton.icon(
            key: const Key('startMonitoringButton'),
            onPressed: _startMonitoring,
            icon: const Icon(Icons.monitor_heart_rounded, size: 20),
            label: const Text('Scan'),
          ),
          OutlinedButton.icon(
            key: const Key('uninstallButton'),
            onPressed: _confirmUninstall,
            icon: const Icon(Icons.delete_outline, size: 20),
            label: const Text('Uninstall'),
          ),
          OutlinedButton.icon(
            key: const Key('backupButton'),
            onPressed: _startBackup,
            icon: const Icon(Icons.backup_outlined, size: 20),
            label: const Text('Backup'),
          ),
          OutlinedButton.icon(
            key: const Key('restoreConfigButton'),
            onPressed: _startRestoreConfig,
            icon: const Icon(Icons.settings_backup_restore_rounded, size: 20),
            label: const Text('Restore config'),
          ),
          FilledButton.icon(
            key: const Key('deployButton'),
            onPressed: _startDeployment,
            icon: const Icon(Icons.rocket_launch_rounded, size: 20),
            label: const Text('Deploy'),
          ),
        ],
      ),
    );
  }
}
