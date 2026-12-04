import 'dart:convert';
import 'dart:io';

import 'package:flutter_test/flutter_test.dart';

import 'package:deployment_orchestrator_app/native_orchestrator.dart';

class FakeCommandExecutor implements CommandExecutor {
  FakeCommandExecutor(this.handler);

  final Future<CommandResult> Function(String, List<String>) handler;
  final List<List<String>> calls = [];
  final List<Duration?> timeouts = [];
  bool _cancelled = false;

  @override
  bool get isCancelled => _cancelled;

  @override
  void cancel() => _cancelled = true;

  @override
  Future<CommandResult> run(
    String executable,
    List<String> arguments, {
    required String workingDirectory,
    Duration? timeout,
  }) async {
    calls.add([executable, ...arguments]);
    timeouts.add(timeout);
    return handler(executable, arguments);
  }
}

void main() {
  late Directory projectRoot;

  setUp(() async {
    projectRoot = await Directory.systemTemp.createTemp('native-orchestrator-');
    await Directory(
      '${projectRoot.path}${Platform.pathSeparator}installer_scripts',
    ).create();
    await Directory(
      '${projectRoot.path}${Platform.pathSeparator}utility_scripts',
    ).create();
  });

  tearDown(() async {
    if (projectRoot.existsSync()) {
      await projectRoot.delete(recursive: true);
    }
  });

  test(
    'deploys enabled scripts in order and records structured warnings',
    () async {
      final logs = <String>[];
      final sharedHistory = Directory(
        '${projectRoot.path}${Platform.pathSeparator}shared-history',
      );
      final executor = FakeCommandExecutor((_, arguments) async {
        if (arguments.contains('ping') ||
            arguments.contains('Invoke-Command')) {
          return const CommandResult(exitCode: 0);
        }
        if (arguments.any(
          (value) => value.endsWith('InstallAudioDeviceCmdlets.ps1'),
        )) {
          return const CommandResult(
            exitCode: 0,
            stdout: 'INFO: Audio installed\nWARNING: Restart recommended\n',
          );
        }
        return const CommandResult(
          exitCode: 0,
          stdout: 'INFO: Cleanup complete',
        );
      });
      final orchestrator = NativeOrchestrator(
        projectRoot: projectRoot.path,
        historyRoot: sharedHistory.path,
        maxWorkers: 2,
        executor: executor,
        onLog: logs.add,
        clock: () => DateTime.utc(2026, 9, 16, 12),
      );

      final report = await orchestrator.deploy(
        ['PC-001', 'PC-001'],
        const DeploymentOptions(
          audioRecall: true,
          displayRecall: false,
          bgInfoInstall: false,
          desktopShortcuts: false,
          bgInfoFolder: '',
        ),
      );

      final pcs = report['pcs'] as List<dynamic>;
      expect(pcs, hasLength(1));
      final pc = pcs.single as Map<String, dynamic>;
      expect(pc['highest_severity'], 'warning');
      final scripts = pc['scripts'] as List<dynamic>;
      expect(scripts.map((item) => (item as Map<String, dynamic>)['name']), [
        r'installer_scripts\InstallAudioDeviceCmdlets.ps1',
        r'installer_scripts\Cleanup.ps1',
      ]);
      expect((scripts.first as Map<String, dynamic>)['messages'], [
        'Restart recommended',
      ]);
      expect(
        logs.any((line) => line.contains('PC-001: Deployment complete')),
        isTrue,
      );

      final record = File(
        '${sharedHistory.path}${Platform.pathSeparator}deployment_records'
        '${Platform.pathSeparator}pc-001.json',
      );
      final intent =
          jsonDecode(await record.readAsString()) as Map<String, dynamic>;
      expect(intent['audio_recall'], isTrue);
      expect(intent['display_recall'], isFalse);
    },
  );

  test('reports a failed ping without running installer scripts', () async {
    final executor = FakeCommandExecutor((_, arguments) async {
      if (arguments.contains('-Command')) {
        return const CommandResult(exitCode: 0);
      }
      return const CommandResult(exitCode: 1);
    });
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: executor,
    );

    final report = await orchestrator.deploy(
      ['OFFLINE-PC'],
      const DeploymentOptions(
        audioRecall: true,
        displayRecall: true,
        bgInfoInstall: false,
        desktopShortcuts: true,
        bgInfoFolder: '',
      ),
    );

    final pc = (report['pcs'] as List<dynamic>).single as Map<String, dynamic>;
    expect(pc['highest_severity'], 'warning');
    expect(pc['scripts'], isEmpty);
    expect(
      (pc['issues'] as List<dynamic>).single,
      containsPair('message', 'Ping test failed'),
    );
    expect(executor.calls, hasLength(2));
    // The execution policy check has no limit; the ping does.
    expect(executor.timeouts, [null, CommandTimeouts.connectivity]);
  });

  test(
    'kills a command that runs past its timeout and reports a failure',
    () async {
      final executor = ProcessCommandExecutor();
      final stopwatch = Stopwatch()..start();

      final result = await executor.run(
        'powershell.exe',
        [
          '-NoLogo',
          '-NoProfile',
          '-NonInteractive',
          '-Command',
          'Write-Output started; Start-Sleep -Seconds 60',
        ],
        workingDirectory: projectRoot.path,
        timeout: const Duration(seconds: 3),
      );

      expect(stopwatch.elapsed, lessThan(const Duration(seconds: 30)));
      expect(result.exitCode, -1);
      expect(result.stderr, contains('ERROR: Timed out after 3 second(s).'));
    },
    skip: Platform.isWindows ? false : 'Uses powershell.exe and taskkill.',
  );

  test('deploys to localhost without requiring WinRM', () async {
    final executor = FakeCommandExecutor((_, arguments) async {
      if (arguments.contains('Invoke-Command')) {
        return const CommandResult(exitCode: 1);
      }
      return const CommandResult(exitCode: 0);
    });
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: executor,
    );

    final report = await orchestrator.deploy(
      ['LOCALHOST'],
      const DeploymentOptions(
        audioRecall: false,
        displayRecall: false,
        bgInfoInstall: false,
        desktopShortcuts: false,
        bgInfoFolder: '',
      ),
    );

    final pc = (report['pcs'] as List<dynamic>).single as Map<String, dynamic>;
    expect(pc['highest_severity'], 'info');
    expect(
      executor.calls.where((call) => call.contains('Invoke-Command')),
      isEmpty,
    );
    expect(
      executor.calls.any(
        (call) => call.any((value) => value.endsWith(r'Cleanup.ps1')),
      ),
      isTrue,
    );
  });

  test(
    'monitor parses PowerShell JSON and includes deployment intent',
    () async {
      final progress = <String>[];
      final executor = FakeCommandExecutor((_, _) async {
        return const CommandResult(
          exitCode: 0,
          stdout:
              'diagnostic output\n'
              '{"pc":"PC-002","online":true,"winrm":true,'
              '"cts_deployed":true,"audio_configured":true,'
              '"display_configured":true,"logout_shortcut":true,'
              '"reboot_shortcut":true,"bginfo_deployed":false,'
              '"bginfo_executable":false,"bginfo_profile":false,'
              '"bginfo_background":false,"bginfo_startup":false,'
              '"bginfo_startup_method":"",'
              '"audio_device_cmdlets_versions":["3.3"],'
              '"display_config_versions":["6.0.1"]}',
        );
      });
      final deployment = NativeOrchestrator(
        projectRoot: projectRoot.path,
        maxWorkers: 1,
        executor: FakeCommandExecutor((_, arguments) async {
          if (arguments.contains('ping') ||
              arguments.contains('Invoke-Command')) {
            return const CommandResult(exitCode: 0);
          }
          return const CommandResult(exitCode: 0);
        }),
      );
      await deployment.deploy(
        ['PC-002'],
        const DeploymentOptions(
          audioRecall: true,
          displayRecall: true,
          bgInfoInstall: false,
          desktopShortcuts: true,
          bgInfoFolder: '',
        ),
      );
      final backupRecords = Directory(
        '${projectRoot.path}${Platform.pathSeparator}logs'
        '${Platform.pathSeparator}backup_records',
      );
      await backupRecords.create(recursive: true);
      await File(
        '${backupRecords.path}${Platform.pathSeparator}pc-002.json',
      ).writeAsString(
        jsonEncode({'pc': 'PC-002', 'recorded_at': '2026-09-18T15:00:00.000Z'}),
      );

      final monitor = NativeOrchestrator(
        projectRoot: projectRoot.path,
        maxWorkers: 1,
        executor: executor,
        onMonitoringProgress: progress.add,
        clock: () => DateTime.utc(2026, 9, 18, 16, 29),
      );
      final report = await monitor.monitor(['PC-002']);

      final pc =
          (report['pcs'] as List<dynamic>).single as Map<String, dynamic>;
      expect(pc['online'], isTrue);
      expect(pc['audio_device_cmdlets_versions'], ['3.3']);
      expect(pc['scanned_at'], '2026-09-18T16:29:00.000Z');
      expect(
        (pc['deployment_intent'] as Map<String, dynamic>)['desktop_shortcuts'],
        isTrue,
      );
      expect(pc['backup_recorded_at'], '2026-09-18T15:00:00.000Z');
      expect(progress, ['PC-002']);
    },
  );

  test('monitor returns a complete failure shape for invalid output', () async {
    final executor = FakeCommandExecutor(
      (_, _) async => const CommandResult(exitCode: 0, stdout: 'not json'),
    );
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: executor,
    );

    final report = await orchestrator.monitor(['PC-003']);
    final pc = (report['pcs'] as List<dynamic>).single as Map<String, dynamic>;

    expect(pc['online'], isFalse);
    expect(pc['winrm'], isFalse);
    expect(pc['error'], startsWith('Invalid PowerShell scan result:'));
    expect(pc['audio_device_cmdlets_versions'], isEmpty);
  });

  test(
    'uninstall runs utility script and monitoring loads its record',
    () async {
      final uninstallExecutor = FakeCommandExecutor(
        (_, _) async =>
            const CommandResult(exitCode: 0, stdout: 'INFO: Removed CTS files'),
      );
      final uninstall = NativeOrchestrator(
        projectRoot: projectRoot.path,
        maxWorkers: 1,
        executor: uninstallExecutor,
        clock: () => DateTime.utc(2026, 9, 17, 12),
      );

      final uninstallReport = await uninstall.uninstall(['PC-004']);
      final uninstallResult =
          (uninstallReport['pcs'] as List<dynamic>).single
              as Map<String, dynamic>;
      expect(uninstallResult['success'], isTrue);
      expect(
        uninstallExecutor.calls.last,
        contains(endsWith(r'utility_scripts\uninstall.ps1')),
      );

      final record = File(
        '${projectRoot.path}${Platform.pathSeparator}logs'
        '${Platform.pathSeparator}uninstall_records'
        '${Platform.pathSeparator}pc-004.json',
      );
      expect(record.existsSync(), isTrue);

      final monitor = NativeOrchestrator(
        projectRoot: projectRoot.path,
        maxWorkers: 1,
        executor: FakeCommandExecutor(
          (_, _) async => const CommandResult(
            exitCode: 0,
            stdout:
                '{"pc":"PC-004","online":true,"winrm":true,'
                '"cts_deployed":false}',
          ),
        ),
      );
      final monitorReport = await monitor.monitor(['PC-004']);
      final monitoredPc =
          (monitorReport['pcs'] as List<dynamic>).single
              as Map<String, dynamic>;
      expect(monitoredPc['uninstall_recorded_at'], isNotEmpty);
    },
  );

  test('honors the worker limit while preserving target order', () async {
    var active = 0;
    var maximumActive = 0;
    final executor = FakeCommandExecutor((_, arguments) async {
      active++;
      if (active > maximumActive) maximumActive = active;
      await Future<void>.delayed(const Duration(milliseconds: 10));
      active--;
      final pc = arguments.last;
      return CommandResult(
        exitCode: 0,
        stdout: '{"pc":"$pc","online":true,"winrm":true}',
      );
    });
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 2,
      executor: executor,
    );

    final report = await orchestrator.monitor([
      'PC-1',
      'PC-2',
      'PC-3',
      'PC-4',
      'PC-5',
    ]);
    final pcs = (report['pcs'] as List<dynamic>)
        .map((result) => (result as Map<String, dynamic>)['pc'])
        .toList();

    expect(maximumActive, 2);
    expect(pcs, ['PC-1', 'PC-2', 'PC-3', 'PC-4', 'PC-5']);
  });

  test('uses a process-only bypass for every PowerShell invocation', () async {
    final executor = FakeCommandExecutor((_, arguments) async {
      if (arguments.contains('ping')) {
        return const CommandResult(exitCode: 1);
      }
      return const CommandResult(exitCode: 0);
    });
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: executor,
    );

    await orchestrator.deploy(
      ['OFFLINE-PC'],
      const DeploymentOptions(
        audioRecall: true,
        displayRecall: true,
        bgInfoInstall: false,
        desktopShortcuts: true,
        bgInfoFolder: '',
      ),
    );

    expect(executor.calls, isNotEmpty);
    for (final call in executor.calls) {
      expect(call.first, 'powershell.exe');
      expect(call, containsAllInOrder(['-ExecutionPolicy', 'Bypass']));
    }
  });

  test('blocks execution when Group Policy requires signed scripts', () async {
    final executor = FakeCommandExecutor(
      (_, _) async => const CommandResult(
        exitCode: 13,
        stdout:
            '{"effective":"AllSigned","machinePolicy":"AllSigned",'
            '"userPolicy":"Undefined"}',
      ),
    );
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: executor,
    );

    expect(
      () => orchestrator.monitor(['PC-001']),
      throwsA(
        isA<PowerShellExecutionPolicyException>().having(
          (error) => error.message,
          'message',
          allOf(contains('AllSigned'), contains('cannot be overridden')),
        ),
      ),
    );
    expect(executor.calls, hasLength(1));
  });

  test(
    'runs the wallpaper overlay installer with its folder before Cleanup',
    () async {
      final executor = FakeCommandExecutor(
        (_, _) async => const CommandResult(exitCode: 0, stdout: 'INFO: ok'),
      );
      final history = Directory(
        '${projectRoot.path}${Platform.pathSeparator}history',
      );
      final orchestrator = NativeOrchestrator(
        projectRoot: projectRoot.path,
        historyRoot: history.path,
        maxWorkers: 1,
        executor: executor,
      );

      final report = await orchestrator.deploy(
        ['localhost'],
        const DeploymentOptions(
          audioRecall: false,
          displayRecall: false,
          bgInfoInstall: false,
          desktopShortcuts: false,
          bgInfoFolder: r'C:\BGInfo\Old',
          wallpaperOverlayInstall: true,
          wallpaperOverlayFolder: r'C:\Profiles\Fall',
        ),
      );

      final pc =
          (report['pcs'] as List<dynamic>).single as Map<String, dynamic>;
      expect(
        (pc['scripts'] as List<dynamic>).map(
          (item) => (item as Map<String, dynamic>)['name'],
        ),
        [
          r'installer_scripts\InstallWallpaperOverlay.ps1',
          r'installer_scripts\Cleanup.ps1',
        ],
      );
      final overlayCall = executor.calls.singleWhere(
        (call) =>
            call.any((arg) => arg.endsWith('InstallWallpaperOverlay.ps1')),
      );
      expect(overlayCall.sublist(overlayCall.length - 3), [
        'localhost',
        'false',
        r'C:\Profiles\Fall',
      ]);
      expect(overlayCall, isNot(contains(r'C:\BGInfo\Old')));
      final cleanupCall = executor.calls.singleWhere(
        (call) => call.any((arg) => arg.endsWith('Cleanup.ps1')),
      );
      expect(cleanupCall.last, 'false');

      final record = File(
        '${history.path}${Platform.pathSeparator}deployment_records'
        '${Platform.pathSeparator}localhost.json',
      );
      final intent =
          jsonDecode(await record.readAsString()) as Map<String, dynamic>;
      expect(intent['wallpaper_overlay_install'], isTrue);
      expect(intent['bginfo_install'], isFalse);
    },
  );

  test('rejects Wallpaper Overlay without a folder', () async {
    final orchestrator = NativeOrchestrator(
      projectRoot: projectRoot.path,
      maxWorkers: 1,
      executor: FakeCommandExecutor(
        (_, _) async => const CommandResult(exitCode: 0),
      ),
    );

    expect(
      () => orchestrator.deploy(
        ['PC-001'],
        const DeploymentOptions(
          audioRecall: true,
          displayRecall: true,
          bgInfoInstall: false,
          desktopShortcuts: true,
          bgInfoFolder: '',
          wallpaperOverlayInstall: true,
          wallpaperOverlayFolder: '  ',
        ),
      ),
      throwsArgumentError,
    );
  });
}
