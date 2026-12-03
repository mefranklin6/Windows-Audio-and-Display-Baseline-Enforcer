// Runs the real apply_wallpaper_overlay.ps1 through the app's renderer bridge,
// so the request/response contract between Dart and PowerShell is covered.
//
// Every other test fakes PowerShell. These start real Windows PowerShell
// processes, so they are skipped unless CTS_POWERSHELL_TESTS=1 is set (CI sets
// it). They only use the renderer's read-only modes: nothing on the computer
// changes.
//
//   $env:CTS_POWERSHELL_TESTS = '1'
//   flutter test test/integration
@Tags(['powershell'])
library;

import 'dart:io';
import 'dart:ui' as ui;

import 'package:deployment_orchestrator_app/native_orchestrator.dart';
import 'package:deployment_orchestrator_app/wallpaper_overlay.dart';
import 'package:flutter_test/flutter_test.dart';

final _skip = !Platform.isWindows
    ? 'Needs Windows PowerShell.'
    : Platform.environment['CTS_POWERSHELL_TESTS'] != '1'
    ? 'Starts real PowerShell; set CTS_POWERSHELL_TESTS=1 to run.'
    : null;

/// The repository root; `flutter test` runs in deployment_orchestrator_app.
final _projectRoot = Directory.current.parent.path;

Future<ui.Image> _decode(String path) async {
  final codec = await ui.instantiateImageCodec(await File(path).readAsBytes());
  final frame = await codec.getNextFrame();
  codec.dispose();
  return frame.image;
}

Future<void> _expectPreview(
  WallpaperOverlayRenderer renderer,
  Directory profile, {
  required int width,
  required int height,
}) async {
  final config = WallpaperOverlayConfig.starter();
  final result = await renderer.renderPreview(
    config: config,
    assetDirectory: profile.path,
    width: width,
    height: height,
    sampleValues: const {'UserName': 'Preview Person'},
  );

  expect(result.errors, isEmpty);
  expect(result.success, isTrue);

  final image = await _decode(result.imagePath!);
  expect(image.width, width);
  expect(image.height, height);
  image.dispose();

  expect(result.blockBounds, hasLength(config.blocks.length));
  for (final bounds in result.blockBounds) {
    expect(bounds.width, greaterThan(0), reason: '$bounds');
    expect(bounds.height, greaterThan(0), reason: '$bounds');
    expect(bounds.left, greaterThanOrEqualTo(0), reason: '$bounds');
    expect(bounds.top, greaterThanOrEqualTo(0), reason: '$bounds');
    expect(bounds.right, lessThanOrEqualTo(width), reason: '$bounds');
    // Bottom blocks sit above the taskbar.
    expect(
      bounds.bottom,
      lessThanOrEqualTo(height * (1 - wallpaperOverlayTaskbarFraction)),
      reason: '$bounds',
    );
  }
}

void main() {
  TestWidgetsFlutterBinding.ensureInitialized();

  late Directory temp;

  setUp(() async {
    temp = await Directory.systemTemp.createTemp('wallpaper_powershell_test');
  });

  tearDown(() async {
    // The preview server may still hold the folder for a moment after it stops.
    for (var attempt = 0; attempt < 20; attempt++) {
      try {
        if (await temp.exists()) await temp.delete(recursive: true);
        return;
      } on FileSystemException {
        await Future<void>.delayed(const Duration(milliseconds: 250));
      }
    }
  });

  Directory folder(String name) =>
      Directory('${temp.path}${Platform.pathSeparator}$name')..createSync();

  test(
    'the preview server renders at each requested size',
    () async {
      final renderer = WallpaperOverlayRenderer(
        projectRoot: _projectRoot,
        workDirectory: folder('work'),
      );
      addTearDown(renderer.dispose);
      final profile = folder('profile');

      // Several requests to one long-running server process.
      await _expectPreview(renderer, profile, width: 1280, height: 720);
      await _expectPreview(renderer, profile, width: 1440, height: 1080);
      await _expectPreview(renderer, profile, width: 2520, height: 1080);
    },
    skip: _skip,
    timeout: const Timeout(Duration(minutes: 3)),
  );

  test(
    'a one-off renderer process returns the same contract',
    () async {
      final renderer = WallpaperOverlayRenderer(
        projectRoot: _projectRoot,
        executor: ProcessCommandExecutor(),
        workDirectory: folder('work'),
      );
      addTearDown(renderer.dispose);

      await _expectPreview(
        renderer,
        folder('profile'),
        width: 1728,
        height: 1080,
      );
    },
    skip: _skip,
    timeout: const Timeout(Duration(minutes: 3)),
  );

  test(
    'test read resolves values on this computer',
    () async {
      final renderer = WallpaperOverlayRenderer(
        projectRoot: _projectRoot,
        executor: ProcessCommandExecutor(),
        workDirectory: folder('work'),
      );
      addTearDown(renderer.dispose);

      final result = await renderer.resolveFields(
        config: WallpaperOverlayConfig.starter(),
        assetDirectory: '',
      );

      expect(result.success, isTrue, reason: '${result.errors}');
      expect(
        result.values['ComputerName']?.toLowerCase(),
        Platform.environment['COMPUTERNAME']?.toLowerCase(),
      );
      expect(result.values['UserName'], isNotEmpty);
    },
    skip: _skip,
    timeout: const Timeout(Duration(minutes: 2)),
  );
}
