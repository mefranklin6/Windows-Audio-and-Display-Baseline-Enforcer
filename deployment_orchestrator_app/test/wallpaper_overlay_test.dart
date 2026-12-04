import 'dart:async';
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
    Duration? timeout,
  }) async {
    calls.add([executable, ...arguments]);
    return handler(arguments);
  }
}

String _argAfter(List<String> call, String name) =>
    call[call.indexOf(name) + 1];

/// Stands in for `apply_wallpaper_overlay.ps1 -Serve`: answers request files
/// in the serve folder the way the real server does.
class FakePreviewServer implements BackgroundProcess {
  FakePreviewServer(this.directory, {this.stopAfter});

  final Directory directory;

  /// Stop (as if the process died) after this many answers.
  final int? stopAfter;
  final List<String> requests = [];
  final Completer<int> _exit = Completer<int>();
  bool killed = false;

  @override
  Future<int> get exitCode => _exit.future;

  @override
  void kill() {
    killed = true;
    if (!_exit.isCompleted) _exit.complete(-1);
  }

  Future<void> serve() async {
    final request = File('${directory.path}\\request.json');
    while (!_exit.isCompleted) {
      if (stopAfter != null && requests.length >= stopAfter!) {
        _exit.complete(1);
        return;
      }
      if (request.existsSync()) {
        final String text;
        try {
          text = request.readAsStringSync();
          request.deleteSync();
        } on FileSystemException {
          // Still being renamed into place, or briefly opened by antivirus
          // (as on CI runners). The real server retries the same way.
          await Future<void>.delayed(const Duration(milliseconds: 5));
          continue;
        }
        requests.add(text);
        final body = jsonDecode(text) as Map<String, dynamic>;
        File(body['output'] as String).writeAsBytesSync([1, 2, 3]);
        File('${directory.path}\\response_${body['id']}.txt').writeAsStringSync(
          'INFO: Preview written\n'
          '{"width":800,"height":600,"blocks":'
          '[{"left":5,"top":6,"width":7,"height":8}]}\n'
          '@@END ${body['id']} 0\n',
        );
      }
      await Future<void>.delayed(const Duration(milliseconds: 5));
    }
  }
}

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

    test('saves a new profile and loads it back', () async {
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

    test('replaces a saved profile without leaving temp files', () async {
      final folder = Directory('${temp.path}${Platform.pathSeparator}p');
      await saveWallpaperOverlayConfig(
        folder,
        WallpaperOverlayConfig.starter(),
      );
      final changed = WallpaperOverlayConfig.starter()
        ..backgroundColor = '#123456';

      await saveWallpaperOverlayConfig(folder, changed);

      expect(folder.listSync().map((e) => e.uri.pathSegments.last), [
        wallpaperOverlayConfigFileName,
      ]);
      final loaded = await loadWallpaperOverlayConfig(folder);
      expect(loaded?.backgroundColor, '#123456');
    });

    test('a failed save keeps the previous profile', () async {
      final folder = Directory('${temp.path}${Platform.pathSeparator}p');
      await saveWallpaperOverlayConfig(
        folder,
        WallpaperOverlayConfig.starter(),
      );
      final before = await wallpaperOverlayConfigFile(folder).readAsString();
      // A folder where the temp file goes makes the write fail part way.
      Directory('${wallpaperOverlayConfigFile(folder).path}.$pid.tmp')
          .createSync();
      final changed = WallpaperOverlayConfig.starter()
        ..backgroundColor = '#123456';

      await expectLater(
        saveWallpaperOverlayConfig(folder, changed),
        throwsA(isA<FileSystemException>()),
      );

      expect(await wallpaperOverlayConfigFile(folder).readAsString(), before);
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

  test('text block backdrops round-trip and are validated', () {
    final block = OverlayTextBlock.fromJson({
      'anchor': 'center',
      'blur': 40,
      'boxColor': '#102030',
      'boxOpacity': 65,
      'lines': [
        {'text': 'Hi'},
      ],
    });
    expect(
      (block.blur, block.boxColor, block.boxOpacity),
      (40.0, '#102030', 65.0),
    );
    final json = block.toJson();
    expect(json['blur'], 40.0);
    expect(json['boxColor'], '#102030');
    expect(json['boxOpacity'], 65.0);

    // Without a backdrop the keys are left out.
    final plain = OverlayTextBlock().toJson();
    expect(plain.containsKey('blur'), isFalse);
    expect(plain.containsKey('boxColor'), isFalse);
    expect(plain.containsKey('boxOpacity'), isFalse);

    final config = WallpaperOverlayConfig.starter();
    config.blocks.first
      ..blur = 120
      ..boxColor = '#80102030'
      ..boxOpacity = -1;
    final problems = config.validate();
    expect(problems, contains('Text block 1 blur must be from 0 to 100.'));
    expect(problems, contains('Text block 1 box color must be #RRGGBB.'));
    expect(
      problems,
      contains('Text block 1 box opacity must be from 0 to 100 percent.'),
    );
  });

  group('preview drag and resize', () {
    test('bottom positions are measured from the top of the taskbar', () {
      final block = OverlayTextBlock(anchor: 'bottomRight');
      // The taskbar is 48 px tall at 1080; the box ends 2% (21.6 px) above it.
      placeOverlayBlock(
        block,
        left: 1500,
        top: 1080 - 48 - 21.6 - 100,
        width: 400,
        height: 100,
        screenWidth: 1920,
        screenHeight: 1080,
      );
      expect(block.anchor, 'bottomRight');
      expect(block.offsetY, 2.0);
      expect(block.offsetX, closeTo(1.04, 0.001));
    });

    test('a dragged block becomes custom, placed by its aligned edge', () {
      OverlayTextBlock place(String align) {
        final block = OverlayTextBlock(anchor: 'bottomRight', align: align);
        placeOverlayBlock(
          block,
          left: 192,
          top: 108,
          width: 400,
          height: 100,
          screenWidth: 1920,
          screenHeight: 1080,
          custom: true,
        );
        return block;
      }

      final left = place('left');
      expect((left.anchor, left.offsetX, left.offsetY), ('custom', 10.0, 10.0));
      // Center: 192 + 200 = 392 px; right: 592 px.
      expect(place('center').offsetX, 20.42);
      expect(place('right').offsetX, 30.83);

      // Custom offsets validate, and a block that is already custom stays so.
      final config = WallpaperOverlayConfig.starter()
        ..blocks.first.anchor = 'custom';
      expect(config.validate(), isEmpty);
      final again = place('left');
      placeOverlayBlock(
        again,
        left: 0,
        top: 0,
        width: 10,
        height: 10,
        screenWidth: 1920,
        screenHeight: 1080,
      );
      expect((again.anchor, again.offsetX), ('custom', 0.0));
    });

    test('placing a block keeps its anchor and sets offsets from the edge', () {
      OverlayTextBlock place(String anchor) {
        final block = OverlayTextBlock(anchor: anchor);
        placeOverlayBlock(
          block,
          left: 192,
          top: 108,
          width: 400,
          height: 100,
          screenWidth: 1920,
          screenHeight: 1080,
        );
        return block;
      }

      final topLeft = place('topLeft');
      expect(
        (topLeft.anchor, topLeft.offsetX, topLeft.offsetY),
        ('topLeft', 10.0, 10.0),
      );
      // 1920 - 192 - 400 = 1328 px from the right; from the top of the
      // 48 px taskbar, 1032 - 108 - 100 = 824.
      final bottomRight = place('bottomRight');
      expect(bottomRight.offsetX, 69.17);
      expect(bottomRight.offsetY, 76.3);
      // Center: block center 392 vs screen center 960, 158 vs 540.
      final center = place('center');
      expect(center.offsetX, -29.58);
      expect(center.offsetY, -35.37);

      // Offsets stay inside the allowed range.
      final far = OverlayTextBlock(anchor: 'topLeft');
      placeOverlayBlock(
        far,
        left: -5000,
        top: 99999,
        width: 10,
        height: 10,
        screenWidth: 1920,
        screenHeight: 1080,
      );
      expect((far.offsetX, far.offsetY), (-100.0, 100.0));
      expect(far.lines, isNotEmpty);
    });

    test('scaling a block scales every line and respects size limits', () {
      final block = OverlayTextBlock(
        lines: [
          OverlayLine(size: 2, outlineWidth: 2),
          OverlayLine(size: 10, outline: null, outlineWidth: 0),
        ],
      );
      expect(scaleOverlayBlock(block, 1.5), 1.5);
      expect(block.lines.map((l) => l.size), [3.0, 15.0]);
      expect(block.lines.first.outlineWidth, 3.0);

      // 15% can grow at most to 50%, so the whole block stops there.
      final used = scaleOverlayBlock(block, 10);
      expect(used, closeTo(50 / 15, 1e-9));
      expect(block.lines.last.size, 50.0);
      expect(block.lines.first.size, 10.0);

      // Shrinking stops when the smallest line reaches 0.5%.
      scaleOverlayBlock(block, 0.001);
      expect(block.lines.first.size, 0.5);
      expect(block.lines.last.size, 2.5);
    });

    test('reads the block layout from the last stdout line', () {
      final bounds = parseWallpaperPreviewLayout(
        'INFO: Preview written\r\n'
        '{"width":1920,"height":1080,"blocks":['
        '{"left":10.5,"top":20,"width":300,"height":40.25},'
        '{"left":0,"top":0,"width":0,"height":12}]}\r\n',
      );
      expect(bounds, hasLength(2));
      expect(bounds.first.left, 10.5);
      expect(bounds.first.right, 310.5);
      expect(bounds.first.bottom, 60.25);
      expect(bounds.last.width, 0);

      expect(parseWallpaperPreviewLayout('INFO: Preview written'), isEmpty);
      expect(parseWallpaperPreviewLayout('{"blocks":[{"left":"x"}]}'), isEmpty);
      expect(parseWallpaperPreviewLayout('{"blocks":[1]}'), isEmpty);
      expect(parseWallpaperPreviewLayout('{not json'), isEmpty);
    });

    test('preview results carry the block layout', () async {
      final work = Directory('${temp.path}${Platform.pathSeparator}layout');
      await work.create();
      final executor = RecordingExecutor((arguments) {
        File(_argAfter(arguments, '-PreviewOutput')).writeAsBytesSync([9]);
        return const CommandResult(
          exitCode: 0,
          stdout:
              'INFO: Preview written\n'
              '{"width":800,"height":600,"blocks":'
              '[{"left":1,"top":2,"width":3,"height":4}]}',
        );
      });
      final result =
          await WallpaperOverlayRenderer(
            projectRoot: r'C:\Project',
            executor: executor,
            workDirectory: work,
          ).renderPreview(
            config: WallpaperOverlayConfig.starter(),
            assetDirectory: temp.path,
            width: 800,
            height: 600,
          );
      expect(result.success, isTrue);
      expect(result.blockBounds.single.top, 2);
    });
  });

  group('registry paths', () {
    test('accepts the forms admins copy and paste', () {
      for (final (text, hive, path) in [
        (
          r'Computer\HKEY_LOCAL_MACHINE\SOFTWARE\Contoso',
          'HKLM',
          r'SOFTWARE\Contoso',
        ),
        (r'HKEY_CURRENT_USER\Software\Contoso\', 'HKCU', r'Software\Contoso'),
        (r'HKLM\SOFTWARE\Contoso', 'HKLM', r'SOFTWARE\Contoso'),
        (r'hkcu:\Software\Contoso', 'HKCU', r'Software\Contoso'),
        (r'Registry::HKEY_LOCAL_MACHINE\SOFTWARE', 'HKLM', 'SOFTWARE'),
        (
          r'Microsoft.PowerShell.Core\Registry::HKEY_LOCAL_MACHINE\SOFTWARE\X',
          'HKLM',
          r'SOFTWARE\X',
        ),
        ('HKLM/SOFTWARE/Contoso', 'HKLM', r'SOFTWARE\Contoso'),
        (r'HKEY_LOCAL_MACHINE', 'HKLM', ''),
      ]) {
        final parsed = parseRegistryKeyPath(text);
        expect(
          (parsed.hive, parsed.path, parsed.error),
          (hive, path, null),
          reason: text,
        );
      }
      // No hive: a path within the field's current hive.
      final bare = parseRegistryKeyPath(r'\SOFTWARE\\Contoso\');
      expect((bare.hive, bare.path), (null, r'SOFTWARE\Contoso'));
      expect(
        parseRegistryKeyPath(r'HKEY_USERS\S-1-5-18').error,
        contains('Only HKEY_LOCAL_MACHINE and HKEY_CURRENT_USER'),
      );
      expect(
        formatRegistryKeyPath('HKCU', r'\Software\Contoso\'),
        r'HKEY_CURRENT_USER\Software\Contoso',
      );
      expect(formatRegistryKeyPath('HKLM', ''), 'HKEY_LOCAL_MACHINE');
    });

    test('reads reg.exe query output', () {
      final listing = parseRegQueryOutput(
        '\r\nHKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\r\n'
            '    Asset Tag    REG_SZ    A 12  34\r\n'
            '    (Default)    REG_SZ    \r\n'
            '    Count    REG_DWORD    0x2a\r\n'
            '    Empty    REG_SZ\r\n\r\n'
            'HKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\\zeta\r\n'
            'HKEY_LOCAL_MACHINE\\SOFTWARE\\Contoso\\Alpha\r\n',
        r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso',
      );
      expect(listing.subkeys, ['Alpha', 'zeta']);
      expect(listing.values.map((v) => v.displayName), [
        '(Default)',
        'Asset Tag',
        'Count',
        'Empty',
      ]);
      expect(listing.values[1].data, 'A 12  34');
      expect(listing.values[2].type, 'REG_DWORD');
      expect(listing.values.first.name, '');
    });

    test('lists a key read-only and reports errors', () async {
      final executor = RecordingExecutor(
        (arguments) => arguments[1].endsWith('Contoso')
            ? const CommandResult(
                exitCode: 0,
                stdout:
                    '\r\nHKEY_CURRENT_USER\\Software\\Contoso\r\n'
                    '    Tag    REG_SZ    x\r\n',
              )
            : const CommandResult(
                exitCode: 1,
                stderr: 'ERROR: Access is denied.\r\n',
              ),
      );
      final listing = await queryRegistryKey(
        executor,
        hive: 'HKCU',
        path: r'Software\Contoso',
        view: 32,
      );
      expect(listing.values.single.name, 'Tag');
      expect(executor.calls.single, [
        'reg.exe',
        'query',
        r'HKEY_CURRENT_USER\Software\Contoso',
        '/reg:32',
      ]);
      final denied = await queryRegistryKey(
        executor,
        hive: 'HKLM',
        path: 'SECURITY',
      );
      expect(denied.error, 'Access is denied.');
    });
  });

  group('preview server', () {
    test('keeps one server for many previews', () async {
      final work = Directory('${temp.path}\\serve')..createSync();
      final starts = <List<String>>[];
      FakePreviewServer? server;
      final executor = RecordingExecutor(
        (_) => const CommandResult(exitCode: 1, stderr: 'not expected'),
      );
      final renderer = WallpaperOverlayRenderer(
        projectRoot: r'C:\Project',
        executor: executor,
        workDirectory: work,
        processStarter: (executable, arguments, {required workingDirectory}) {
          starts.add([executable, ...arguments]);
          server = FakePreviewServer(work);
          unawaited(server!.serve());
          return Future.value(server!);
        },
      );
      final config = WallpaperOverlayConfig.starter();
      for (var i = 0; i < 3; i++) {
        final result = await renderer.renderPreview(
          config: config,
          assetDirectory: r'C:\Profiles\Zoë',
          width: 800,
          height: 600,
          sampleValues: const {'UserName': 'Zoë'},
        );
        expect(result.success, isTrue);
        expect(result.blockBounds.single.height, 8);
        expect(result.imagePath, endsWith('.bmp'));
      }
      expect(starts, hasLength(1));
      expect(executor.calls, isEmpty);
      final start = starts.single;
      expect(start, containsAllInOrder(['-ExecutionPolicy', 'Bypass']));
      expect(start, contains('-Serve'));
      expect(_argAfter(start, '-ServeDirectory'), work.path);
      expect(_argAfter(start, '-ParentProcessId'), '$pid');
      // Requests are pure ASCII, so the console code page cannot garble them.
      final request = server!.requests.last;
      expect(request.codeUnits.every((unit) => unit < 128), isTrue);
      expect(request, contains(r'Zo\u00eb'));
      final decoded = jsonDecode(request) as Map<String, dynamic>;
      expect(decoded['assetDirectory'], r'C:\Profiles\Zoë');
      expect((decoded['samples'] as Map)['UserName'], 'Zoë');

      await renderer.dispose();
      expect(server!.killed, isTrue);
    });

    test(
      'falls back to one process per preview when the server stops',
      () async {
        final work = Directory('${temp.path}\\serve')..createSync();
        var starts = 0;
        final executor = RecordingExecutor((arguments) {
          File(_argAfter(arguments, '-PreviewOutput')).writeAsBytesSync([9]);
          return const CommandResult(
            exitCode: 0,
            stdout: 'INFO: Preview written',
          );
        });
        final renderer = WallpaperOverlayRenderer(
          projectRoot: r'C:\Project',
          executor: executor,
          workDirectory: work,
          processStarter: (executable, arguments, {required workingDirectory}) {
            starts++;
            final server = FakePreviewServer(work, stopAfter: 0);
            unawaited(server.serve());
            return Future.value(server);
          },
        );
        for (var i = 0; i < 3; i++) {
          final result = await renderer.renderPreview(
            config: WallpaperOverlayConfig.starter(),
            assetDirectory: temp.path,
            width: 800,
            height: 600,
          );
          expect(result.success, isTrue);
        }
        // Two failed starts, then it stops trying.
        expect(starts, 2);
        expect(executor.calls, hasLength(3));
        expect(executor.calls.first, contains('-PreviewOutput'));
        await renderer.dispose();
      },
    );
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
