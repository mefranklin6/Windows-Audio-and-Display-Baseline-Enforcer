import 'dart:convert';
import 'dart:io';

import 'package:flutter_test/flutter_test.dart';

import 'package:deployment_orchestrator_app/native_orchestrator.dart';
import 'package:deployment_orchestrator_app/wallpaper_overlay.dart';

class RecordingExecutor implements CommandExecutor {
  RecordingExecutor(this.handler);

  final CommandResult Function(List<String> arguments) handler;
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
    calls.add([executable, ...arguments]);
    return handler(arguments);
  }
}

String _argAfter(List<String> call, String name) =>
    call[call.indexOf(name) + 1];

void main() {
  late Directory temp;

  setUp(() async {
    temp = await Directory.systemTemp.createTemp('wallpaper-overlay-test-');
  });

  tearDown(() async {
    if (temp.existsSync()) await temp.delete(recursive: true);
  });

  group('config model', () {
    test('starter layout is valid and has no site-specific values', () {
      final config = WallpaperOverlayConfig.starter();
      expect(config.validate(), isEmpty);
      expect(
        config.fields.where((f) => f.source == OverlayFieldSource.registry),
        isEmpty,
      );
      expect(config.usesImage, isFalse);
    });

    test('the committed example profile is valid', () async {
      final file = File(
        '..${Platform.pathSeparator}examples${Platform.pathSeparator}'
        'wallpaper_overlay${Platform.pathSeparator}'
        '$wallpaperOverlayConfigFileName',
      );
      final config = WallpaperOverlayConfig.decode(await file.readAsString());
      expect(config.validate(), isEmpty);
    });

    test('round-trips through JSON', () {
      final config = WallpaperOverlayConfig.starter()
        ..backgroundImage = 'campus.jpg'
        ..backgroundColor = null
        ..fields.add(
          OverlayField(
            name: 'AssetTag',
            source: OverlayFieldSource.registry,
            path: r'SOFTWARE\Contoso',
            value: 'AssetTag',
            view: 32,
            fallback: 'Unknown',
          ),
        );
      config.blocks.first.lines.first.outline = null;

      final decoded = WallpaperOverlayConfig.decode(config.encode());

      expect(decoded.toJson(), config.toJson());
      expect(decoded.backgroundImage, 'campus.jpg');
      expect(decoded.fields.last.view, 32);
      expect(decoded.blocks.first.lines.first.outline, isNull);
      final json = jsonDecode(config.encode()) as Map<String, dynamic>;
      expect(json['schemaVersion'], wallpaperOverlaySchemaVersion);
      expect(json['background'], {'image': 'campus.jpg'});
    });

    test('reports invalid values', () {
      final config = WallpaperOverlayConfig(
        backgroundImage: r'..\secret.jpg',
        fields: [
          OverlayField(
            name: 'Tag',
            source: OverlayFieldSource.registry,
            hive: 'HKU',
            path: '',
          ),
          OverlayField(name: 'tag', builtin: 'NotABuiltin'),
          OverlayField(name: '1bad', source: OverlayFieldSource.env),
        ],
        blocks: [
          OverlayTextBlock(
            anchor: 'middle',
            offsetX: 150,
            lines: [OverlayLine(text: '{Missing}', fill: 'red', size: 80)],
          ),
        ],
      );

      final problems = config.validate().join('\n');

      expect(problems, contains('background image must be a file name'));
      expect(problems, contains('hive must be HKLM or HKCU'));
      expect(problems, contains('registry key path'));
      expect(problems, contains('defined more than once'));
      expect(problems, contains('unknown built-in value'));
      expect(problems, contains('name must start with a letter'));
      expect(problems, contains('unknown position'));
      expect(problems, contains('offsets must be from -100 to 100'));
      expect(problems, contains('uses {Missing}'));
      expect(problems, contains('text color must be #RRGGBB'));
      expect(problems, contains('size must be from 0.5 to 50'));
    });

    test('requires exactly one background kind and a known schema', () {
      final config = WallpaperOverlayConfig.decode(
        '{"schemaVersion": 2, "background": {"image": "a.jpg", '
        '"color": "#000000"}}',
      );
      final problems = config.validate().join('\n');
      expect(problems, contains('schemaVersion must be 1'));
      expect(problems, contains('either a background image or a background'));
    });

    test('rejects wrongly typed JSON', () {
      expect(
        () => WallpaperOverlayConfig.decode(
          '{"background": {"color": "#000000"}, "blocks": [{"lines": '
          '[{"size": "big"}]}]}',
        ),
        throwsFormatException,
      );
      expect(() => WallpaperOverlayConfig.decode('[]'), throwsFormatException);
    });
  });

  group('profile folders', () {
    test('requires the config file', () async {
      final result = await validateWallpaperOverlayFolder(temp);
      expect(result.isValid, isFalse);
      expect(result.errors.single, contains(wallpaperOverlayConfigFileName));
    });

    test('requires the referenced background image', () async {
      final config = WallpaperOverlayConfig.starter()
        ..backgroundImage = 'bg.png'
        ..backgroundColor = null;
      await saveWallpaperOverlayConfig(temp, config);

      var result = await validateWallpaperOverlayFolder(temp);
      expect(result.errors.single, contains('bg.png is not in the folder'));

      await File('${temp.path}${Platform.pathSeparator}bg.png')
          .writeAsBytes([0]);
      result = await validateWallpaperOverlayFolder(temp);
      expect(result.isValid, isTrue);
      expect(result.config?.backgroundImage, 'bg.png');
    });

    test('reports unreadable JSON', () async {
      await wallpaperOverlayConfigFile(temp).writeAsString('{not json');
      final result = await validateWallpaperOverlayFolder(temp);
      expect(result.errors.single, contains('could not be read'));
    });

    test('saves atomically and loads back', () async {
      final folder = Directory('${temp.path}${Platform.pathSeparator}new');
      await saveWallpaperOverlayConfig(
        folder,
        WallpaperOverlayConfig.starter(),
      );
      expect(folder.listSync().map((e) => e.uri.pathSegments.last), [
        wallpaperOverlayConfigFileName,
      ]);
      final loaded = await loadWallpaperOverlayConfig(folder);
      expect(loaded?.toJson(), WallpaperOverlayConfig.starter().toJson());
    });

    test('imports an image into the folder', () async {
      final source = File('${temp.path}${Platform.pathSeparator}photo.JPG');
      await source.writeAsBytes([1, 2, 3]);
      final profile = Directory('${temp.path}${Platform.pathSeparator}p');

      final name = await importWallpaperOverlayImage(profile, source);

      expect(name, 'photo.JPG');
      expect(
        File('${profile.path}${Platform.pathSeparator}photo.JPG')
            .readAsBytesSync(),
        [1, 2, 3],
      );
      // Importing a file already in the folder is a no-op.
      expect(
        await importWallpaperOverlayImage(
          profile,
          File('${profile.path}${Platform.pathSeparator}photo.JPG'),
        ),
        'photo.JPG',
      );
      await expectLater(
        importWallpaperOverlayImage(
          profile,
          File('${temp.path}${Platform.pathSeparator}notes.txt'),
        ),
        throwsFormatException,
      );
    });
  });

  group('renderer bridge', () {
    test('renders a preview with read-only arguments', () async {
      final work = Directory('${temp.path}${Platform.pathSeparator}work');
      await work.create();
      late RecordingExecutor executor;
      executor = RecordingExecutor((arguments) {
        File(_argAfter(arguments, '-PreviewOutput')).writeAsBytesSync([9]);
        return const CommandResult(
          exitCode: 0,
          stdout:
              "WARNING: Font 'X' is not installed; using Segoe UI instead.\n"
              'INFO: Preview written',
        );
      });
      final renderer = WallpaperOverlayRenderer(
        projectRoot: r'C:\Project',
        executor: executor,
        workDirectory: work,
      );

      final result = await renderer.renderPreview(
        config: WallpaperOverlayConfig.starter(),
        assetDirectory: r'C:\Profiles\Fall',
        width: 2560,
        height: 1440,
        sampleValues: const {'UserName': 'jdoe'},
      );

      expect(result.success, isTrue);
      expect(result.warnings, [
        "Font 'X' is not installed; using Segoe UI instead.",
      ]);
      expect(result.errors, isEmpty);
      final call = executor.calls.single;
      expect(call.first, 'powershell.exe');
      expect(call, containsAllInOrder(['-ExecutionPolicy', 'Bypass', '-File']));
      expect(
        _argAfter(call, '-File'),
        r'C:\Project\installer_scripts\local_scripts\apply_wallpaper_overlay.ps1',
      );
      expect(_argAfter(call, '-AssetDirectory'), r'C:\Profiles\Fall');
      expect(_argAfter(call, '-PreviewWidth'), '2560');
      expect(_argAfter(call, '-PreviewHeight'), '1440');
      expect(
        jsonDecode(
          File(_argAfter(call, '-SampleValuesPath')).readAsStringSync(),
        ),
        {'UserName': 'jdoe'},
      );
      expect(
        WallpaperOverlayConfig.decode(
          File(_argAfter(call, '-ConfigPath')).readAsStringSync(),
        ).toJson(),
        WallpaperOverlayConfig.starter().toJson(),
      );
    });

    test('reports renderer errors', () async {
      final renderer = WallpaperOverlayRenderer(
        projectRoot: temp.path,
        executor: RecordingExecutor(
          (_) => const CommandResult(
            exitCode: 1,
            stdout:
                'ERROR: Wallpaper Overlay failed: Background image not found',
          ),
        ),
        workDirectory: temp,
      );

      final result = await renderer.renderPreview(
        config: WallpaperOverlayConfig.starter(),
        assetDirectory: temp.path,
        width: 1920,
        height: 1080,
      );

      expect(result.success, isFalse);
      expect(result.imagePath, isNull);
      expect(result.errors.single, contains('Background image not found'));
    });

    test('reads resolved field values from the last JSON line', () async {
      final executor = RecordingExecutor(
        (_) => const CommandResult(
          exitCode: 0,
          stdout:
              'WARNING: Could not query Win32_BIOS\n'
              '{"fields":{"UserName":"jdoe","SerialNumber":""},"warnings":[]}',
        ),
      );
      final renderer = WallpaperOverlayRenderer(
        projectRoot: temp.path,
        executor: executor,
        workDirectory: temp,
      );

      final result = await renderer.resolveFields(
        config: WallpaperOverlayConfig.starter(),
        assetDirectory: '',
      );

      expect(result.success, isTrue);
      expect(result.values, {'UserName': 'jdoe', 'SerialNumber': ''});
      expect(result.warnings, ['Could not query Win32_BIOS']);
      expect(executor.calls.single, contains('-ResolveFieldsOnly'));
      expect(executor.calls.single, isNot(contains('-AssetDirectory')));
    });
  });
}
