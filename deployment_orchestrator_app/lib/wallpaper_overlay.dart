// Wallpaper Overlay: the built-in replacement for Sysinternals BGInfo.
//
// This file holds the config model, validation and file handling, plus the
// bridge that runs the PowerShell renderer for previews. It has no widgets so
// it can be unit tested. The validation rules must match
// installer_scripts/local_scripts/apply_wallpaper_overlay.ps1.

import 'dart:convert';
import 'dart:io';

import 'native_orchestrator.dart';

const wallpaperOverlayConfigFileName = 'wallpaper_overlay.json';
const wallpaperOverlaySchemaVersion = 1;
const wallpaperOverlayRendererScript =
    r'installer_scripts\local_scripts\apply_wallpaper_overlay.ps1';
const wallpaperOverlayImageExtensions = {
  '.jpg',
  '.jpeg',
  '.png',
  '.bmp',
  '.gif',
};

/// Built-in values the renderer can resolve, with a description for the UI.
const wallpaperOverlayBuiltins = <String, String>{
  'UserName': 'Signed-in user name',
  'UserDomain': 'Signed-in user domain',
  'UserUpn': 'Signed-in user UPN (domain accounts only)',
  'ComputerName': 'Computer name',
  'MachineDomain': 'Computer domain or workgroup',
  'IPv4Address': 'IPv4 address',
  'OSCaption': 'Windows edition',
  'OSBuild': 'Windows version and build',
  'BiosSerialNumber': 'BIOS serial number / service tag',
  'Manufacturer': 'Computer manufacturer',
  'Model': 'Computer model',
  'BootTime': 'Last boot time',
  'RenderDate': 'Date the wallpaper was drawn',
};

const wallpaperOverlayAnchors = <String, String>{
  'topLeft': 'Top left',
  'topCenter': 'Top center',
  'topRight': 'Top right',
  'middleLeft': 'Middle left',
  'center': 'Center',
  'middleRight': 'Middle right',
  'bottomLeft': 'Bottom left',
  'bottomCenter': 'Bottom center',
  'bottomRight': 'Bottom right',
};

const wallpaperOverlayAlignments = <String, String>{
  'left': 'Left',
  'center': 'Center',
  'right': 'Right',
};

enum OverlayFieldSource { builtin, env, registry }

final _fieldNamePattern = RegExp(r'^[A-Za-z][A-Za-z0-9_]{0,63}$');
final _envNamePattern = RegExp(r'^[A-Za-z0-9_().-]{1,128}$');
final _colorPattern = RegExp(r'^#([0-9A-Fa-f]{6}|[0-9A-Fa-f]{8})$');
final _controlCharacters = RegExp(r'[\x00-\x1F]');
final _tokenPattern = RegExp(r'\{([A-Za-z][A-Za-z0-9_]{0,63})\}');

bool isWallpaperOverlayColor(String? value) =>
    value != null && _colorPattern.hasMatch(value);

bool isWallpaperOverlayImageName(String? name) {
  if (name == null || name.trim().isEmpty || name.length > 255) return false;
  if (RegExp(r'[\\/:*?"<>|]').hasMatch(name) || name.contains('..')) {
    return false;
  }
  final dot = name.lastIndexOf('.');
  if (dot < 0) return false;
  return wallpaperOverlayImageExtensions.contains(
    name.substring(dot).toLowerCase(),
  );
}

/// Field names referenced as `{Name}` in [text].
Iterable<String> wallpaperOverlayTokens(String text) =>
    _tokenPattern.allMatches(text).map((match) => match.group(1)!);

class OverlayField {
  OverlayField({
    required this.name,
    this.source = OverlayFieldSource.builtin,
    this.builtin = 'UserName',
    this.variable = '',
    this.hive = 'HKLM',
    this.path = '',
    this.value = '',
    this.view = 64,
    this.fallback = '',
  });

  factory OverlayField.fromJson(Map<String, dynamic> json) {
    final source = switch (json['source']) {
      'builtin' => OverlayFieldSource.builtin,
      'env' => OverlayFieldSource.env,
      'registry' => OverlayFieldSource.registry,
      final other => throw FormatException(
        'Field source must be builtin, env or registry, not "$other".',
      ),
    };
    return OverlayField(
      name: _string(json, 'name'),
      source: source,
      builtin: _string(json, 'builtin', 'UserName'),
      variable: _string(json, 'variable'),
      hive: _string(json, 'hive', 'HKLM'),
      path: _string(json, 'path'),
      value: _string(json, 'value'),
      view: _number(json, 'view', 64).toInt(),
      fallback: _string(json, 'fallback'),
    );
  }

  String name;
  OverlayFieldSource source;
  String builtin;
  String variable;
  String hive;
  String path;
  String value;
  int view;
  String fallback;

  Map<String, dynamic> toJson() => {
    'name': name,
    'source': source.name,
    if (source == OverlayFieldSource.builtin) 'builtin': builtin,
    if (source == OverlayFieldSource.env) 'variable': variable,
    if (source == OverlayFieldSource.registry) ...{
      'hive': hive,
      'path': path,
      'value': value,
      'view': view,
    },
    if (fallback.isNotEmpty) 'fallback': fallback,
  };

  OverlayField copy() => OverlayField.fromJson(toJson());

  /// Short description of where the value comes from, for lists and reports.
  String get sourceDescription => switch (source) {
    OverlayFieldSource.builtin => wallpaperOverlayBuiltins[builtin] ?? builtin,
    OverlayFieldSource.env => 'Environment variable %$variable%',
    OverlayFieldSource.registry =>
      '$hive\\$path\\${value.isEmpty ? '(Default)' : value} ($view-bit)',
  };
}

class OverlayLine {
  OverlayLine({
    this.text = '',
    this.font = 'Segoe UI',
    this.size = 3,
    this.bold = false,
    this.italic = false,
    this.fill = '#FFFFFF',
    this.outline = '#000000',
    this.outlineWidth = 2,
  });

  factory OverlayLine.fromJson(Map<String, dynamic> json) => OverlayLine(
    text: _string(json, 'text'),
    font: _string(json, 'font', 'Segoe UI'),
    size: _number(json, 'size', 3),
    bold: _bool(json, 'bold'),
    italic: _bool(json, 'italic'),
    fill: _string(json, 'fill', '#FFFFFF'),
    outline: json['outline'] == null ? null : _string(json, 'outline'),
    outlineWidth: _number(json, 'outlineWidth', 0),
  );

  String text;
  String font;

  /// Font size in percent of the screen height.
  double size;
  bool bold;
  bool italic;
  String fill;

  /// Outline color, or null for no outline.
  String? outline;

  /// Outline width in pixels at 1080p; scaled with the screen height.
  double outlineWidth;

  Map<String, dynamic> toJson() => {
    'text': text,
    'font': font,
    'size': size,
    'bold': bold,
    'italic': italic,
    'fill': fill,
    if (outline != null) 'outline': outline,
    if (outline != null) 'outlineWidth': outlineWidth,
  };

  OverlayLine copy() => OverlayLine.fromJson(toJson());
}

class OverlayTextBlock {
  OverlayTextBlock({
    this.anchor = 'center',
    this.offsetX = 0,
    this.offsetY = 0,
    this.align = 'left',
    this.lineSpacing = 1,
    List<OverlayLine>? lines,
  }) : lines = lines ?? [OverlayLine(text: 'New text')];

  factory OverlayTextBlock.fromJson(Map<String, dynamic> json) =>
      OverlayTextBlock(
        anchor: _string(json, 'anchor', 'center'),
        offsetX: _number(json, 'offsetX', 0),
        offsetY: _number(json, 'offsetY', 0),
        align: _string(json, 'align', 'left'),
        lineSpacing: _number(json, 'lineSpacing', 1),
        lines: _list(json, 'lines').map(OverlayLine.fromJson).toList(),
      );

  String anchor;

  /// Offsets in percent of the screen, measured inward from the anchored edge.
  double offsetX;
  double offsetY;
  String align;
  double lineSpacing;
  List<OverlayLine> lines;

  Map<String, dynamic> toJson() => {
    'anchor': anchor,
    'offsetX': offsetX,
    'offsetY': offsetY,
    'align': align,
    'lineSpacing': lineSpacing,
    'lines': [for (final line in lines) line.toJson()],
  };

  OverlayTextBlock copy() => OverlayTextBlock.fromJson(toJson());
}

class WallpaperOverlayConfig {
  WallpaperOverlayConfig({
    this.backgroundImage,
    this.backgroundColor,
    List<OverlayField>? fields,
    List<OverlayTextBlock>? blocks,
  }) : fields = fields ?? [],
       blocks = blocks ?? [];

  /// A neutral starting layout with no site-specific values.
  factory WallpaperOverlayConfig.starter() {
    OverlayLine info(String text) =>
        OverlayLine(text: text, size: 2.6, bold: true, outlineWidth: 2);
    return WallpaperOverlayConfig(
      backgroundColor: '#1F3A5F',
      fields: [
        OverlayField(name: 'UserName', builtin: 'UserName'),
        OverlayField(name: 'ComputerName', builtin: 'ComputerName'),
        OverlayField(
          name: 'SerialNumber',
          builtin: 'BiosSerialNumber',
          fallback: 'Unknown',
        ),
        OverlayField(
          name: 'IPAddress',
          builtin: 'IPv4Address',
          fallback: 'Not connected',
        ),
      ],
      blocks: [
        OverlayTextBlock(
          anchor: 'center',
          offsetY: -8,
          align: 'center',
          lines: [
            OverlayLine(text: 'Signed in as', fill: '#D0D0D0'),
            OverlayLine(
              text: '{UserName}',
              size: 9,
              bold: true,
              fill: '#00CCFF',
              outlineWidth: 4,
            ),
          ],
        ),
        OverlayTextBlock(
          anchor: 'bottomRight',
          offsetX: 2.5,
          offsetY: 6,
          align: 'right',
          lineSpacing: 1.3,
          lines: [
            info('Computer: {ComputerName}'),
            info('Serial: {SerialNumber}'),
            info('IP: {IPAddress}'),
          ],
        ),
      ],
    );
  }

  factory WallpaperOverlayConfig.fromJson(Map<String, dynamic> json) {
    final background = json['background'];
    if (background is! Map) {
      throw const FormatException('background must be an object.');
    }
    return WallpaperOverlayConfig(
      backgroundImage: background['image'] as String?,
      backgroundColor: background['color'] as String?,
      fields: _list(json, 'fields').map(OverlayField.fromJson).toList(),
      blocks: _list(json, 'blocks').map(OverlayTextBlock.fromJson).toList(),
    )..schemaVersion = json['schemaVersion'];
  }

  factory WallpaperOverlayConfig.decode(String text) {
    final decoded = jsonDecode(text);
    if (decoded is! Map<String, dynamic>) {
      throw const FormatException('The config must be a JSON object.');
    }
    return WallpaperOverlayConfig.fromJson(decoded);
  }

  /// The schema version read from disk; always written as the current one.
  Object? schemaVersion = wallpaperOverlaySchemaVersion;
  String? backgroundImage;
  String? backgroundColor;
  List<OverlayField> fields;
  List<OverlayTextBlock> blocks;

  bool get usesImage => backgroundImage != null;

  Map<String, dynamic> toJson() => {
    'schemaVersion': wallpaperOverlaySchemaVersion,
    'background': {
      if (backgroundImage != null) 'image': backgroundImage,
      if (backgroundImage == null) 'color': backgroundColor ?? '#000000',
    },
    'fields': [for (final field in fields) field.toJson()],
    'blocks': [for (final block in blocks) block.toJson()],
  };

  String encode() => '${const JsonEncoder.withIndent('  ').convert(this)}\n';

  WallpaperOverlayConfig copy() => WallpaperOverlayConfig.decode(encode());

  /// Returns every problem found; an empty list means the config is valid.
  List<String> validate() {
    final problems = <String>[];
    if (schemaVersion != wallpaperOverlaySchemaVersion) {
      problems.add('schemaVersion must be $wallpaperOverlaySchemaVersion.');
    }

    if ((backgroundImage == null) == (backgroundColor == null)) {
      problems.add('Choose either a background image or a background color.');
    } else if (backgroundImage != null &&
        !isWallpaperOverlayImageName(backgroundImage)) {
      problems.add(
        'The background image must be a file name ending in .jpg, .jpeg, '
        '.png, .bmp or .gif.',
      );
    } else if (backgroundColor != null &&
        !isWallpaperOverlayColor(backgroundColor)) {
      problems.add('The background color must be #RRGGBB or #AARRGGBB.');
    }

    if (fields.length > 64) problems.add('At most 64 fields are allowed.');
    final seen = <String>{};
    for (var i = 0; i < fields.length; i++) {
      final field = fields[i];
      var label = 'Field ${i + 1}';
      if (!_fieldNamePattern.hasMatch(field.name)) {
        problems.add(
          '$label name must start with a letter and contain only letters, '
          'digits and underscores (max 64).',
        );
      } else {
        label = "Field '${field.name}'";
        if (!seen.add(field.name.toLowerCase())) {
          problems.add('$label is defined more than once.');
        }
      }
      if (field.fallback.length > 256) {
        problems.add('$label fallback must be at most 256 characters.');
      }
      switch (field.source) {
        case OverlayFieldSource.builtin:
          if (!wallpaperOverlayBuiltins.containsKey(field.builtin)) {
            problems.add('$label has an unknown built-in value.');
          }
        case OverlayFieldSource.env:
          if (!_envNamePattern.hasMatch(field.variable)) {
            problems.add('$label needs an environment variable name.');
          }
        case OverlayFieldSource.registry:
          if (field.hive != 'HKLM' && field.hive != 'HKCU') {
            problems.add('$label hive must be HKLM or HKCU.');
          }
          if (field.path.trim().isEmpty ||
              field.path.length > 512 ||
              _controlCharacters.hasMatch(field.path)) {
            problems.add(
              '$label needs a registry key path such as SOFTWARE\\Contoso.',
            );
          }
          if (field.value.length > 256) {
            problems.add('$label value name must be at most 256 characters.');
          }
          if (field.view != 32 && field.view != 64) {
            problems.add('$label view must be 32 or 64.');
          }
      }
    }

    if (blocks.length > 32) problems.add('At most 32 text blocks are allowed.');
    final fieldNames = {for (final field in fields) field.name.toLowerCase()};
    for (var b = 0; b < blocks.length; b++) {
      final block = blocks[b];
      final label = 'Text block ${b + 1}';
      if (!wallpaperOverlayAnchors.containsKey(block.anchor)) {
        problems.add('$label has an unknown position.');
      }
      if (!_inRange(block.offsetX, -100, 100) ||
          !_inRange(block.offsetY, -100, 100)) {
        problems.add('$label offsets must be from -100 to 100 percent.');
      }
      if (!wallpaperOverlayAlignments.containsKey(block.align)) {
        problems.add('$label alignment must be left, center or right.');
      }
      if (!_inRange(block.lineSpacing, 0.5, 3)) {
        problems.add('$label line spacing must be from 0.5 to 3.');
      }
      if (block.lines.isEmpty || block.lines.length > 64) {
        problems.add('$label must have from 1 to 64 lines.');
      }
      for (var l = 0; l < block.lines.length; l++) {
        final line = block.lines[l];
        final lineLabel = '$label, line ${l + 1}';
        if (line.text.length > 512) {
          problems.add('$lineLabel text must be at most 512 characters.');
        }
        for (final token in wallpaperOverlayTokens(line.text)) {
          if (!fieldNames.contains(token.toLowerCase())) {
            problems.add(
              '$lineLabel uses {$token}, but there is no field with that name.',
            );
          }
        }
        if (line.font.isEmpty || line.font.length > 64) {
          problems.add('$lineLabel needs a font name.');
        }
        if (!_inRange(line.size, 0.5, 50)) {
          problems.add('$lineLabel size must be from 0.5 to 50 percent.');
        }
        if (!isWallpaperOverlayColor(line.fill)) {
          problems.add('$lineLabel text color must be #RRGGBB or #AARRGGBB.');
        }
        if (line.outline != null && !isWallpaperOverlayColor(line.outline)) {
          problems.add(
            '$lineLabel outline color must be #RRGGBB or #AARRGGBB.',
          );
        }
        if (!_inRange(line.outlineWidth, 0, 20)) {
          problems.add('$lineLabel outline width must be from 0 to 20.');
        }
      }
    }
    return problems;
  }
}

bool _inRange(double value, double min, double max) =>
    value.isFinite && value >= min && value <= max;

String _string(Map<String, dynamic> json, String key, [String fallback = '']) {
  final value = json[key];
  if (value == null) return fallback;
  if (value is String) return value;
  throw FormatException('$key must be text.');
}

double _number(Map<String, dynamic> json, String key, double fallback) {
  final value = json[key];
  if (value == null) return fallback;
  if (value is num) return value.toDouble();
  throw FormatException('$key must be a number.');
}

bool _bool(Map<String, dynamic> json, String key) {
  final value = json[key];
  if (value == null) return false;
  if (value is bool) return value;
  throw FormatException('$key must be true or false.');
}

List<Map<String, dynamic>> _list(Map<String, dynamic> json, String key) {
  final value = json[key];
  if (value == null) return const [];
  if (value is! List) throw FormatException('$key must be a list.');
  return [
    for (final item in value)
      if (item is Map<String, dynamic>)
        item
      else
        throw FormatException('Each entry in $key must be an object.'),
  ];
}

///////////////////////////////////////////////////////////////////////////////
// Profile folders
///////////////////////////////////////////////////////////////////////////////

const wallpaperOverlayFolderHelp = '''Wallpaper overlay folder: a profile folder made with the Wallpaper designer. It can be located anywhere accessible from this computer.

The folder contains:
• wallpaper_overlay.json (the layout)
• The background image named in the layout, if it uses an image

Use "Open designer" to create a new profile or edit an existing one.

Example: C:\\Deployment Assets\\WallpaperOverlay\\Fall''';

class WallpaperOverlayFolderValidation {
  const WallpaperOverlayFolderValidation(this.errors, {this.config});

  final List<String> errors;
  final WallpaperOverlayConfig? config;

  bool get isValid => errors.isEmpty;
}

File wallpaperOverlayConfigFile(Directory folder) => File(
  '${folder.path}${Platform.pathSeparator}$wallpaperOverlayConfigFileName',
);

/// Reads the config in [folder], or returns null if the folder has none.
/// Throws [FormatException] or [FileSystemException] if it can't be read.
Future<WallpaperOverlayConfig?> loadWallpaperOverlayConfig(
  Directory folder,
) async {
  final file = wallpaperOverlayConfigFile(folder);
  if (!await file.exists()) return null;
  final text = await file.readAsString();
  return WallpaperOverlayConfig.decode(text);
}

Future<WallpaperOverlayFolderValidation> validateWallpaperOverlayFolder(
  Directory folder,
) async {
  if (!await folder.exists()) {
    return const WallpaperOverlayFolderValidation([
      'The folder does not exist.',
    ]);
  }
  final WallpaperOverlayConfig? config;
  try {
    config = await loadWallpaperOverlayConfig(folder);
  } on FormatException catch (error) {
    return WallpaperOverlayFolderValidation([
      '$wallpaperOverlayConfigFileName could not be read: ${error.message}',
    ]);
  } on FileSystemException catch (error) {
    return WallpaperOverlayFolderValidation([
      'The folder could not be read: ${error.message}',
    ]);
  }
  if (config == null) {
    return const WallpaperOverlayFolderValidation([
      'Add $wallpaperOverlayConfigFileName to the folder. Create it with the '
          'Wallpaper designer.',
    ]);
  }
  final errors = config.validate();
  final image = config.backgroundImage;
  if (image != null && isWallpaperOverlayImageName(image)) {
    final imageFile = File('${folder.path}${Platform.pathSeparator}$image');
    if (!await imageFile.exists()) {
      errors.add('The background image $image is not in the folder.');
    }
  }
  return WallpaperOverlayFolderValidation(errors, config: config);
}

/// Writes the config atomically: a temp file first, then a rename.
Future<void> saveWallpaperOverlayConfig(
  Directory folder,
  WallpaperOverlayConfig config,
) async {
  await folder.create(recursive: true);
  final target = wallpaperOverlayConfigFile(folder);
  final temporary = File('${target.path}.$pid.tmp');
  try {
    await temporary.writeAsString(config.encode(), flush: true);
    await temporary.rename(target.path);
  } finally {
    if (await temporary.exists()) await temporary.delete();
  }
}

/// Copies [source] into [folder] (unless it is already there) and returns
/// the file name to store in the config.
Future<String> importWallpaperOverlayImage(
  Directory folder,
  File source,
) async {
  final name = source.uri.pathSegments.last;
  if (!isWallpaperOverlayImageName(name)) {
    throw FormatException(
      'Choose a .jpg, .jpeg, .png, .bmp or .gif image without special '
      'characters in its name.',
    );
  }
  await folder.create(recursive: true);
  final destination = File('${folder.path}${Platform.pathSeparator}$name');
  if (File(source.absolute.path).absolute.path.toLowerCase() !=
      destination.absolute.path.toLowerCase()) {
    await source.copy(destination.path);
  }
  return name;
}

///////////////////////////////////////////////////////////////////////////////
// Renderer bridge
///////////////////////////////////////////////////////////////////////////////

class WallpaperRenderResult {
  const WallpaperRenderResult({
    required this.success,
    this.imagePath,
    this.warnings = const [],
    this.errors = const [],
    this.values = const {},
  });

  final bool success;
  final String? imagePath;
  final List<String> warnings;
  final List<String> errors;

  /// Resolved field values (only for [WallpaperOverlayRenderer.resolveFields]).
  final Map<String, String> values;
}

/// Runs apply_wallpaper_overlay.ps1 in its read-only modes (preview and
/// field resolution). It never changes the wallpaper on this computer.
class WallpaperOverlayRenderer {
  WallpaperOverlayRenderer({
    required this.projectRoot,
    CommandExecutor? executor,
    this.workDirectory,
  }) : executor = executor ?? ProcessCommandExecutor();

  final String projectRoot;
  final CommandExecutor executor;

  /// Temp folder for preview files; created on first use.
  Directory? workDirectory;
  int _renderCount = 0;

  String get scriptPath =>
      '$projectRoot${Platform.pathSeparator}$wallpaperOverlayRendererScript';

  Future<Directory> _work() async => workDirectory ??= await Directory
      .systemTemp
      .createTemp('wallpaper_overlay_preview');

  /// Writes [config] to a temp file and renders it at [width] x [height].
  /// [assetDirectory] is the profile folder that holds the background image.
  /// [sampleValues] replace resolved values by field name.
  Future<WallpaperRenderResult> renderPreview({
    required WallpaperOverlayConfig config,
    required String assetDirectory,
    required int width,
    required int height,
    Map<String, String> sampleValues = const {},
  }) async {
    final work = await _work();
    final configPath = await _writeConfig(work, config);
    final samplePath = await _writeSamples(work, sampleValues);
    final previous = _renderCount;
    final output =
        '${work.path}${Platform.pathSeparator}preview_${++_renderCount}.png';
    final completed = await _run([
      '-ConfigPath',
      configPath,
      '-AssetDirectory',
      assetDirectory,
      '-PreviewOutput',
      output,
      '-PreviewWidth',
      '$width',
      '-PreviewHeight',
      '$height',
      if (samplePath != null) ...['-SampleValuesPath', samplePath],
    ]);
    final parsed = _parse(completed);
    final success = completed.exitCode == 0 && await File(output).exists();
    // Keep only the newest preview file.
    final old = File(
      '${work.path}${Platform.pathSeparator}preview_$previous.png',
    );
    if (previous > 0 && await old.exists()) {
      try {
        await old.delete();
      } on FileSystemException {
        // The previous preview may still be open; it is cleaned up with the folder.
      }
    }
    return WallpaperRenderResult(
      success: success,
      imagePath: success ? output : null,
      warnings: parsed.warnings,
      errors: success || parsed.errors.isNotEmpty
          ? parsed.errors
          : ['The renderer exited with code ${completed.exitCode}.'],
    );
  }

  /// Resolves every field on this computer without drawing anything.
  Future<WallpaperRenderResult> resolveFields({
    required WallpaperOverlayConfig config,
    required String assetDirectory,
  }) async {
    final work = await _work();
    final configPath = await _writeConfig(work, config);
    final completed = await _run([
      '-ConfigPath',
      configPath,
      if (assetDirectory.isNotEmpty) ...['-AssetDirectory', assetDirectory],
      '-ResolveFieldsOnly',
    ]);
    final parsed = _parse(completed);
    final values = <String, String>{};
    final warnings = [...parsed.warnings];
    for (final line in completed.stdout.split(RegExp(r'[\r\n]+')).reversed) {
      final trimmed = line.trim();
      if (!trimmed.startsWith('{')) continue;
      try {
        final decoded = jsonDecode(trimmed);
        if (decoded is Map && decoded['fields'] is Map) {
          (decoded['fields'] as Map).forEach(
            (key, value) => values['$key'] = '${value ?? ''}',
          );
          break;
        }
      } on FormatException {
        continue;
      }
    }
    final success = completed.exitCode == 0 && parsed.errors.isEmpty;
    return WallpaperRenderResult(
      success: success,
      values: values,
      warnings: warnings,
      errors: success || parsed.errors.isNotEmpty
          ? parsed.errors
          : ['The renderer exited with code ${completed.exitCode}.'],
    );
  }

  /// Removes the temp folder used for previews.
  Future<void> dispose() async {
    final work = workDirectory;
    workDirectory = null;
    if (work != null && await work.exists()) {
      try {
        await work.delete(recursive: true);
      } on FileSystemException {
        // Best effort; the OS temp cleanup removes it later.
      }
    }
  }

  Future<String> _writeConfig(
    Directory work,
    WallpaperOverlayConfig config,
  ) async {
    final file = File('${work.path}${Platform.pathSeparator}config.json');
    await file.writeAsString(config.encode(), flush: true);
    return file.path;
  }

  Future<String?> _writeSamples(
    Directory work,
    Map<String, String> values,
  ) async {
    if (values.isEmpty) return null;
    final file = File('${work.path}${Platform.pathSeparator}sample.json');
    await file.writeAsString(jsonEncode(values), flush: true);
    return file.path;
  }

  Future<CommandResult> _run(List<String> scriptArguments) async {
    try {
      return await executor.run('powershell.exe', [
        '-NoLogo',
        '-NoProfile',
        '-NonInteractive',
        '-ExecutionPolicy',
        'Bypass',
        '-File',
        scriptPath,
        ...scriptArguments,
      ], workingDirectory: projectRoot);
    } on ProcessException catch (error) {
      return CommandResult(
        exitCode: -1,
        stderr: 'Windows PowerShell could not be started: ${error.message}',
      );
    }
  }

  ({List<String> warnings, List<String> errors}) _parse(CommandResult result) {
    final warnings = <String>[];
    final errors = <String>[];
    final prefix = RegExp(r'^(WARNING|WARN|ERROR|FATAL|CRITICAL)\s*[:-]\s*');
    for (final line in result.stdout.split(RegExp(r'[\r\n]+'))) {
      final match = prefix.firstMatch(line.trim());
      if (match == null) continue;
      final message = line.trim().substring(match.end);
      if (match.group(1)!.startsWith('WARN')) {
        warnings.add(message);
      } else {
        errors.add(message);
      }
    }
    for (final line in result.stderr.split(RegExp(r'[\r\n]+'))) {
      if (line.trim().isNotEmpty) errors.add(line.trim());
    }
    return (warnings: warnings, errors: errors);
  }
}
