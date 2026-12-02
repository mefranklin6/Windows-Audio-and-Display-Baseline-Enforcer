// Wallpaper designer: edits a Wallpaper Overlay profile (wallpaper_overlay.json
// plus an optional background image) with a live preview.
//
// The preview is drawn by the same PowerShell renderer the target computers
// run (in its read-only preview mode), so what you see is what deploys.

import 'dart:async';
import 'dart:io';

import 'package:file_selector/file_selector.dart';
import 'package:flutter/material.dart';
import 'package:flutter/services.dart';

import 'native_orchestrator.dart';
import 'wallpaper_overlay.dart';

typedef WallpaperDirectoryPicker = Future<String?> Function(
  String initialDirectory,
);
typedef WallpaperImagePicker = Future<String?> Function(
  String initialDirectory,
);
typedef WallpaperRendererFactory = WallpaperOverlayRenderer Function(
  String projectRoot,
);

/// Folder picker that can create a new folder for a new profile.
Future<String?> pickWallpaperProfileDirectory(String initialDirectory) {
  return getDirectoryPath(
    initialDirectory: initialDirectory,
    confirmButtonText: 'Use this folder',
    canCreateDirectories: true,
  );
}

Future<String?> pickWallpaperBackgroundImage(String initialDirectory) async {
  final file = await openFile(
    initialDirectory: initialDirectory,
    acceptedTypeGroups: const [
      XTypeGroup(
        label: 'Images',
        extensions: ['jpg', 'jpeg', 'png', 'bmp', 'gif'],
      ),
    ],
  );
  return file?.path;
}

/// Opens the designer full screen. Returns the profile folder path if the
/// layout was saved at least once, otherwise null.
Future<String?> showWallpaperDesigner(
  BuildContext context, {
  required String projectRoot,
  String? initialFolder,
  required String defaultParent,
  WallpaperDirectoryPicker directoryPicker = pickWallpaperProfileDirectory,
  WallpaperImagePicker imagePicker = pickWallpaperBackgroundImage,
  WallpaperRendererFactory? rendererFactory,
}) {
  return Navigator.of(context).push<String?>(
    MaterialPageRoute(
      fullscreenDialog: true,
      builder: (_) => WallpaperDesignerPage(
        projectRoot: projectRoot,
        initialFolder: initialFolder,
        defaultParent: defaultParent,
        directoryPicker: directoryPicker,
        imagePicker: imagePicker,
        rendererFactory: rendererFactory,
      ),
    ),
  );
}

const _previewSizes = <(int, int)>[
  (1920, 1080),
  (2560, 1440),
  (3840, 2160),
  (1920, 1200),
  (1366, 768),
];

const _presetColors = <String, String>{
  '#FFFFFF': 'White',
  '#000000': 'Black',
  '#D0D0D0': 'Light grey',
  '#606060': 'Dark grey',
  '#00CCFF': 'Cyan',
  '#FFD700': 'Gold',
  '#FF5A5A': 'Red',
  '#5AD25A': 'Green',
  '#1F3A5F': 'Navy',
};

class WallpaperDesignerPage extends StatefulWidget {
  const WallpaperDesignerPage({
    required this.projectRoot,
    required this.defaultParent,
    required this.directoryPicker,
    required this.imagePicker,
    this.initialFolder,
    this.rendererFactory,
    super.key,
  });

  final String projectRoot;
  final String? initialFolder;
  final String defaultParent;
  final WallpaperDirectoryPicker directoryPicker;
  final WallpaperImagePicker imagePicker;
  final WallpaperRendererFactory? rendererFactory;

  @override
  State<WallpaperDesignerPage> createState() => _WallpaperDesignerPageState();
}

class _WallpaperDesignerPageState extends State<WallpaperDesignerPage> {
  late final WallpaperOverlayRenderer _renderer;
  WallpaperOverlayConfig _config = WallpaperOverlayConfig.starter();
  Directory? _folder;
  String? _savedFolder;
  bool _dirty = false;
  String? _notice;

  // Preview state.
  Timer? _previewTimer;
  bool _rendering = false;
  bool _renderAgain = false;
  bool? _policyChecked;
  String? _policyError;
  Uint8List? _previewBytes;
  String _previewStatus = 'Preview not rendered yet.';
  List<String> _previewWarnings = const [];
  List<String> _previewErrors = const [];
  (int, int) _previewSize = _previewSizes.first;
  String _sampleUserName = '';

  // "Test read on this PC" results.
  bool _resolving = false;
  Map<String, String>? _resolvedValues;
  List<String> _resolveMessages = const [];

  @override
  void initState() {
    super.initState();
    _renderer =
        widget.rendererFactory?.call(widget.projectRoot) ??
        WallpaperOverlayRenderer(projectRoot: widget.projectRoot);
    final initial = widget.initialFolder;
    if (initial != null && initial.trim().isNotEmpty) {
      unawaited(_openFolder(Directory(initial), initialLoad: true));
    } else {
      _notice =
          'New layout. It is saved to a profile folder you choose when you '
          'select Save.';
      _schedulePreview(immediate: true);
    }
  }

  @override
  void dispose() {
    _previewTimer?.cancel();
    unawaited(_renderer.dispose());
    super.dispose();
  }

  ///////////////////////////////////////////////////////////////////////////
  // Profile folder handling
  ///////////////////////////////////////////////////////////////////////////

  Future<void> _openFolder(Directory folder, {bool initialLoad = false}) async {
    String? notice;
    var config = WallpaperOverlayConfig.starter();
    try {
      final loaded = await loadWallpaperOverlayConfig(folder);
      if (loaded == null) {
        notice =
            'This folder has no $wallpaperOverlayConfigFileName yet. Starting '
            'from the starter layout; Save writes it to the folder.';
      } else {
        config = loaded;
        final problems = config.validate();
        if (problems.isNotEmpty) {
          notice = 'The saved layout has problems; fix them before deploying.';
        }
      }
    } on FormatException catch (error) {
      notice =
          '$wallpaperOverlayConfigFileName could not be read (${error.message}). '
          'Starting from the starter layout; Save replaces the file.';
    } on FileSystemException catch (error) {
      notice = 'The folder could not be read: ${error.message}';
    }
    if (!mounted) return;
    setState(() {
      _folder = folder.absolute;
      _config = config;
      _dirty = false;
      _notice = notice;
      _resolvedValues = null;
      _resolveMessages = const [];
    });
    _schedulePreview(immediate: true);
  }

  Future<void> _chooseFolder() async {
    if (_dirty && !await _confirmDiscard()) return;
    final picked = await widget.directoryPicker(
      _folder?.path ?? widget.defaultParent,
    );
    if (picked == null || picked.trim().isEmpty || !mounted) return;
    await _openFolder(Directory(picked));
  }

  Future<bool> _save() async {
    final problems = _config.validate();
    if (problems.isNotEmpty) {
      await _showProblems('Fix these problems before saving', problems);
      return false;
    }
    var folder = _folder;
    if (folder == null) {
      final picked = await widget.directoryPicker(widget.defaultParent);
      if (picked == null || picked.trim().isEmpty || !mounted) return false;
      folder = Directory(picked).absolute;
      final existing = wallpaperOverlayConfigFile(folder);
      if (await existing.exists() && mounted) {
        final replace = await _confirm(
          'Replace the existing layout?',
          'That folder already has $wallpaperOverlayConfigFileName. Saving '
              'replaces it with this layout.',
          'Replace',
        );
        if (!replace) return false;
      }
    }
    if (_config.backgroundImage != null) {
      final image = File(
        '${folder.path}${Platform.pathSeparator}${_config.backgroundImage}',
      );
      if (!await image.exists()) {
        if (mounted) {
          await _showProblems('The background image is missing', [
            'Choose the background image again so it is copied into the '
                'profile folder.',
          ]);
        }
        return false;
      }
    }
    try {
      await saveWallpaperOverlayConfig(folder, _config);
    } on FileSystemException catch (error) {
      if (mounted) {
        await _showProblems('The layout could not be saved', [error.message]);
      }
      return false;
    }
    if (!mounted) return true;
    setState(() {
      _folder = folder;
      _savedFolder = folder!.path;
      _dirty = false;
      _notice = null;
    });
    ScaffoldMessenger.of(context)
        .showSnackBar(SnackBar(content: Text('Saved to ${folder.path}')));
    return true;
  }

  Future<void> _close() async {
    if (_dirty) {
      final choice = await showDialog<String>(
        context: context,
        builder: (dialogContext) => AlertDialog(
          title: const Text('Save changes?'),
          content: const Text('This layout has unsaved changes.'),
          actions: [
            TextButton(
              onPressed: () => Navigator.of(dialogContext).pop('cancel'),
              child: const Text('Cancel'),
            ),
            TextButton(
              key: const Key('designerDiscardButton'),
              onPressed: () => Navigator.of(dialogContext).pop('discard'),
              child: const Text('Discard'),
            ),
            FilledButton(
              onPressed: () => Navigator.of(dialogContext).pop('save'),
              child: const Text('Save'),
            ),
          ],
        ),
      );
      if (choice == null || choice == 'cancel') return;
      if (choice == 'save' && !await _save()) return;
    }
    if (mounted) Navigator.of(context).pop(_savedFolder);
  }

  Future<bool> _confirmDiscard() => _confirm(
    'Discard changes?',
    'This layout has unsaved changes that will be lost.',
    'Discard',
  );

  Future<bool> _confirm(String title, String message, String action) async {
    final result = await showDialog<bool>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Text(title),
        content: Text(message),
        actions: [
          TextButton(
            onPressed: () => Navigator.of(dialogContext).pop(false),
            child: const Text('Cancel'),
          ),
          FilledButton(
            onPressed: () => Navigator.of(dialogContext).pop(true),
            child: Text(action),
          ),
        ],
      ),
    );
    return result ?? false;
  }

  Future<void> _showProblems(String title, List<String> problems) {
    return showDialog<void>(
      context: context,
      builder: (dialogContext) => AlertDialog(
        title: Text(title),
        content: SizedBox(
          width: 520,
          child: SingleChildScrollView(
            child: SelectableText(problems.map((p) => '• $p').join('\n')),
          ),
        ),
        actions: [
          FilledButton(
            onPressed: () => Navigator.of(dialogContext).pop(),
            child: const Text('OK'),
          ),
        ],
      ),
    );
  }

  Future<void> _chooseBackgroundImage() async {
    var folder = _folder;
    if (folder == null) {
      final proceed = await _confirm(
        'Choose a profile folder first',
        'The background image is copied into the profile folder, so choose '
            'or create that folder first.',
        'Choose folder',
      );
      if (!proceed) return;
      final picked = await widget.directoryPicker(widget.defaultParent);
      if (picked == null || picked.trim().isEmpty || !mounted) return;
      folder = Directory(picked).absolute;
      setState(() => _folder = folder);
    }
    final imagePath = await widget.imagePicker(folder.path);
    if (imagePath == null || imagePath.trim().isEmpty || !mounted) return;
    try {
      final name = await importWallpaperOverlayImage(folder, File(imagePath));
      _update(() {
        _config.backgroundImage = name;
        _config.backgroundColor = null;
      });
    } on FormatException catch (error) {
      await _showProblems('That image cannot be used', [error.message]);
    } on FileSystemException catch (error) {
      await _showProblems('The image could not be copied', [error.message]);
    }
  }

  ///////////////////////////////////////////////////////////////////////////
  // Editing and preview
  ///////////////////////////////////////////////////////////////////////////

  void _update(VoidCallback change) {
    setState(() {
      change();
      _dirty = true;
    });
    _schedulePreview();
  }

  void _schedulePreview({bool immediate = false}) {
    _previewTimer?.cancel();
    _previewTimer = Timer(
      immediate ? Duration.zero : const Duration(milliseconds: 600),
      () => unawaited(_renderPreview()),
    );
  }

  Future<bool> _ensurePolicy() async {
    if (_policyChecked != null) return _policyChecked!;
    try {
      await NativeOrchestrator(
        projectRoot: widget.projectRoot,
        maxWorkers: 1,
        executor: _renderer.executor,
      ).verifyPowerShellExecutionPolicy();
      _policyChecked = true;
    } on PowerShellExecutionPolicyException catch (error) {
      _policyChecked = false;
      _policyError = error.message;
    }
    return _policyChecked!;
  }

  Map<String, String> get _sampleValues {
    final name = _sampleUserName.trim();
    if (name.isEmpty) return const {};
    return {
      for (final field in _config.fields)
        if (field.source == OverlayFieldSource.builtin &&
            field.builtin == 'UserName')
          field.name: name,
    };
  }

  Future<void> _renderPreview() async {
    if (_rendering) {
      _renderAgain = true;
      return;
    }
    final problems = _config.validate();
    if (problems.isNotEmpty) {
      setState(() {
        _previewStatus =
            'Preview paused: the layout has ${problems.length} problem'
            '${problems.length == 1 ? '' : 's'} listed in the editor.';
      });
      return;
    }
    if (_config.backgroundImage != null && _folder == null) {
      setState(() => _previewStatus = 'Choose a profile folder to preview.');
      return;
    }
    setState(() {
      _rendering = true;
      _previewStatus = 'Rendering preview…';
    });
    try {
      if (!await _ensurePolicy()) {
        if (!mounted) return;
        setState(() {
          _previewStatus = 'Preview unavailable.';
          _previewErrors = [?_policyError];
        });
        return;
      }
      final result = await _renderer.renderPreview(
        config: _config.copy(),
        assetDirectory: _folder?.path ?? widget.projectRoot,
        width: _previewSize.$1,
        height: _previewSize.$2,
        sampleValues: _sampleValues,
      );
      Uint8List? bytes;
      if (result.success && result.imagePath != null) {
        bytes = await File(result.imagePath!).readAsBytes();
      }
      if (!mounted) return;
      setState(() {
        if (bytes != null) _previewBytes = bytes;
        _previewWarnings = result.warnings;
        _previewErrors = result.errors;
        _previewStatus = result.success
            ? 'Preview updated${result.warnings.isEmpty ? '' : ' with ${result.warnings.length} warning${result.warnings.length == 1 ? '' : 's'}'}.'
            : 'Preview failed.';
      });
    } finally {
      if (mounted) setState(() => _rendering = false);
      if (_renderAgain && mounted) {
        _renderAgain = false;
        unawaited(_renderPreview());
      }
    }
  }

  Future<void> _testReadFields() async {
    final problems = _config.validate();
    if (problems.isNotEmpty) {
      await _showProblems('Fix these problems first', problems);
      return;
    }
    setState(() => _resolving = true);
    try {
      if (!await _ensurePolicy()) {
        if (!mounted) return;
        setState(() => _resolveMessages = [?_policyError]);
        return;
      }
      final result = await _renderer.resolveFields(
        config: _config.copy(),
        assetDirectory: _folder?.path ?? '',
      );
      if (!mounted) return;
      setState(() {
        _resolvedValues = result.values;
        _resolveMessages = [...result.errors, ...result.warnings];
      });
    } finally {
      if (mounted) setState(() => _resolving = false);
    }
  }

  ///////////////////////////////////////////////////////////////////////////
  // Build
  ///////////////////////////////////////////////////////////////////////////

  @override
  Widget build(BuildContext context) {
    final problems = _config.validate();
    return PopScope(
      canPop: false,
      onPopInvokedWithResult: (didPop, _) {
        if (!didPop) unawaited(_close());
      },
      child: CallbackShortcuts(
        bindings: {
          const SingleActivator(LogicalKeyboardKey.keyS, control: true): () =>
              unawaited(_save()),
        },
        child: Focus(
          autofocus: true,
          child: Scaffold(
            appBar: AppBar(
              leading: IconButton(
                key: const Key('designerCloseButton'),
                tooltip: 'Close designer',
                icon: const Icon(Icons.close),
                onPressed: _close,
              ),
              title: Text(
                'Wallpaper designer${_dirty ? ' (unsaved)' : ''}',
                overflow: TextOverflow.ellipsis,
              ),
              actions: [
                TextButton.icon(
                  key: const Key('designerOpenFolderButton'),
                  onPressed: _chooseFolder,
                  icon: const Icon(Icons.folder_open),
                  label: const Text('Open profile'),
                ),
                const SizedBox(width: 8),
                FilledButton.icon(
                  key: const Key('designerSaveButton'),
                  onPressed: _save,
                  icon: const Icon(Icons.save_outlined),
                  label: const Text('Save'),
                ),
                const SizedBox(width: 16),
              ],
            ),
            body: LayoutBuilder(
              builder: (context, constraints) {
                final editor = _buildEditorSections(context, problems);
                final preview = _buildPreview(context);
                if (constraints.maxWidth >= 1100) {
                  return Row(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      SizedBox(
                        width: 560,
                        child: SingleChildScrollView(
                          key: const Key('designerEditor'),
                          padding: const EdgeInsets.all(16),
                          child: Column(
                            crossAxisAlignment: CrossAxisAlignment.stretch,
                            children: editor,
                          ),
                        ),
                      ),
                      const VerticalDivider(width: 1),
                      Expanded(
                        child: SingleChildScrollView(
                          padding: const EdgeInsets.all(16),
                          child: preview,
                        ),
                      ),
                    ],
                  );
                }
                // The editor is small, so build it all at once: lazily built
                // lists dispose focused fields that scroll out of view.
                return SingleChildScrollView(
                  key: const Key('designerEditor'),
                  padding: const EdgeInsets.all(16),
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [preview, const SizedBox(height: 16), ...editor],
                  ),
                );
              },
            ),
          ),
        ),
      ),
    );
  }

  List<Widget> _buildEditorSections(
    BuildContext context,
    List<String> problems,
  ) {
    final theme = Theme.of(context);
    return [
      _SectionCard(
        title: 'Profile folder',
        children: [
          SelectableText(
            _folder?.path ?? 'Not chosen yet. Save asks for a folder.',
            key: const Key('designerFolderPath'),
          ),
          if (_notice != null) ...[
            const SizedBox(height: 8),
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                const Icon(Icons.info_outline, size: 20),
                const SizedBox(width: 8),
                Expanded(child: Text(_notice!)),
              ],
            ),
          ],
        ],
      ),
      if (problems.isNotEmpty)
        Card(
          key: const Key('designerProblems'),
          color: theme.colorScheme.errorContainer,
          child: Padding(
            padding: const EdgeInsets.all(16),
            child: Semantics(
              liveRegion: true,
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Row(
                    children: [
                      Icon(
                        Icons.error_outline,
                        color: theme.colorScheme.onErrorContainer,
                      ),
                      const SizedBox(width: 8),
                      Expanded(
                        child: Text(
                          '${problems.length} problem${problems.length == 1 ? '' : 's'} to fix',
                          style: theme.textTheme.titleSmall?.copyWith(
                            color: theme.colorScheme.onErrorContainer,
                          ),
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 8),
                  for (final problem in problems)
                    Text(
                      '• $problem',
                      style: TextStyle(
                        color: theme.colorScheme.onErrorContainer,
                      ),
                    ),
                ],
              ),
            ),
          ),
        ),
      _buildBackgroundSection(),
      _buildFieldsSection(),
      for (var i = 0; i < _config.blocks.length; i++) _buildBlockSection(i),
      Padding(
        padding: const EdgeInsets.symmetric(vertical: 8),
        child: OutlinedButton.icon(
          key: const Key('designerAddBlockButton'),
          onPressed: _config.blocks.length >= 32
              ? null
              : () => _update(() => _config.blocks.add(OverlayTextBlock())),
          icon: const Icon(Icons.add),
          label: const Text('Add text block'),
        ),
      ),
    ];
  }

  Widget _buildBackgroundSection() {
    final usesImage = _config.usesImage;
    return _SectionCard(
      title: 'Background',
      children: [
        SegmentedButton<bool>(
          key: const Key('designerBackgroundKind'),
          segments: const [
            ButtonSegment(
              value: true,
              icon: Icon(Icons.image_outlined),
              label: Text('Image'),
            ),
            ButtonSegment(
              value: false,
              icon: Icon(Icons.format_color_fill),
              label: Text('Solid color'),
            ),
          ],
          selected: {usesImage},
          onSelectionChanged: (selection) {
            if (selection.first == usesImage) return;
            if (selection.first) {
              unawaited(_chooseBackgroundImage());
            } else {
              _update(() {
                _config.backgroundImage = null;
                _config.backgroundColor ??= '#1F3A5F';
              });
            }
          },
        ),
        const SizedBox(height: 12),
        if (usesImage)
          Row(
            children: [
              Expanded(
                child: Text(
                  'Image: ${_config.backgroundImage}\n'
                  'Scaled to fill each screen; edges may be cropped.',
                ),
              ),
              const SizedBox(width: 8),
              OutlinedButton.icon(
                key: const Key('designerChooseImageButton'),
                onPressed: _chooseBackgroundImage,
                icon: const Icon(Icons.image_search),
                label: const Text('Change'),
              ),
            ],
          )
        else
          _ColorField(
            fieldKey: const Key('designerBackgroundColor'),
            label: 'Background color',
            value: _config.backgroundColor ?? '#000000',
            onChanged: (value) =>
                _update(() => _config.backgroundColor = value),
          ),
      ],
    );
  }

  Widget _buildFieldsSection() {
    return _SectionCard(
      title: 'Fields',
      subtitle:
          'Values read on each computer at login. Use them in text as {Name}.',
      children: [
        for (var i = 0; i < _config.fields.length; i++) _buildFieldEditor(i),
        Wrap(
          spacing: 8,
          runSpacing: 8,
          children: [
            OutlinedButton.icon(
              key: const Key('designerAddFieldButton'),
              onPressed: _config.fields.length >= 64
                  ? null
                  : () => _update(
                      () => _config.fields.add(
                        OverlayField(
                          name: _uniqueFieldName(),
                          builtin: 'ComputerName',
                        ),
                      ),
                    ),
              icon: const Icon(Icons.add),
              label: const Text('Add field'),
            ),
            OutlinedButton.icon(
              key: const Key('designerTestFieldsButton'),
              onPressed: _resolving ? null : _testReadFields,
              icon: const Icon(Icons.fact_check_outlined),
              label: Text(_resolving ? 'Reading…' : 'Test read on this PC'),
            ),
          ],
        ),
        if (_resolvedValues != null || _resolveMessages.isNotEmpty) ...[
          const SizedBox(height: 12),
          Semantics(
            liveRegion: true,
            child: Column(
              key: const Key('designerResolvedValues'),
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Text(
                  'Values on this PC:',
                  style: Theme.of(context).textTheme.titleSmall,
                ),
                for (final entry in (_resolvedValues ?? const {}).entries)
                  SelectableText(
                    '{${entry.key}} = ${entry.value.isEmpty ? '(empty)' : entry.value}',
                  ),
                for (final message in _resolveMessages) Text('Note: $message'),
              ],
            ),
          ),
        ],
      ],
    );
  }

  String _uniqueFieldName() {
    final names = {for (final f in _config.fields) f.name.toLowerCase()};
    var index = _config.fields.length + 1;
    while (names.contains('field$index')) {
      index++;
    }
    return 'Field$index';
  }

  Widget _buildFieldEditor(int index) {
    final field = _config.fields[index];
    return Padding(
      key: ObjectKey(field),
      padding: const EdgeInsets.only(bottom: 16),
      child: DecoratedBox(
        decoration: BoxDecoration(
          border: Border.all(color: Theme.of(context).dividerColor),
          borderRadius: BorderRadius.circular(8),
        ),
        child: Padding(
          padding: const EdgeInsets.all(12),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Row(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Expanded(
                    child: _ModelTextField(
                      fieldKey: Key('designerFieldName-$index'),
                      label: 'Name',
                      value: field.name,
                      onChanged: (value) => _update(() => field.name = value),
                    ),
                  ),
                  IconButton(
                    tooltip: 'Remove field ${field.name}',
                    onPressed: () =>
                        _update(() => _config.fields.removeAt(index)),
                    icon: const Icon(Icons.delete_outline),
                  ),
                ],
              ),
              const SizedBox(height: 12),
              DropdownButtonFormField<OverlayFieldSource>(
                key: ValueKey('fieldSource-$index-${field.source}'),
                initialValue: field.source,
                isExpanded: true,
                decoration: const InputDecoration(
                  labelText: 'Source',
                  border: OutlineInputBorder(),
                ),
                items: const [
                  DropdownMenuItem(
                    value: OverlayFieldSource.builtin,
                    child: Text('Built-in value'),
                  ),
                  DropdownMenuItem(
                    value: OverlayFieldSource.registry,
                    child: Text('Registry value'),
                  ),
                  DropdownMenuItem(
                    value: OverlayFieldSource.env,
                    child: Text('Environment variable'),
                  ),
                ],
                onChanged: (value) {
                  if (value != null) _update(() => field.source = value);
                },
              ),
              const SizedBox(height: 12),
              ...switch (field.source) {
                OverlayFieldSource.builtin => [
                  DropdownButtonFormField<String>(
                    key: ValueKey('fieldBuiltin-$index-${field.builtin}'),
                    initialValue:
                        wallpaperOverlayBuiltins.containsKey(field.builtin)
                        ? field.builtin
                        : null,
                    isExpanded: true,
                    decoration: const InputDecoration(
                      labelText: 'Built-in value',
                      border: OutlineInputBorder(),
                    ),
                    items: [
                      for (final entry in wallpaperOverlayBuiltins.entries)
                        DropdownMenuItem(
                          value: entry.key,
                          child: Text(
                            entry.value,
                            overflow: TextOverflow.ellipsis,
                          ),
                        ),
                    ],
                    onChanged: (value) {
                      if (value != null) _update(() => field.builtin = value);
                    },
                  ),
                ],
                OverlayFieldSource.env => [
                  _ModelTextField(
                    label: 'Environment variable name',
                    helper: 'For example COMPUTERNAME or USERDNSDOMAIN',
                    value: field.variable,
                    onChanged: (value) => _update(() => field.variable = value),
                  ),
                ],
                OverlayFieldSource.registry => [
                  Row(
                    children: [
                      Expanded(
                        child: DropdownButtonFormField<String>(
                          key: ValueKey('fieldHive-$index-${field.hive}'),
                          initialValue: field.hive == 'HKCU' ? 'HKCU' : 'HKLM',
                          isExpanded: true,
                          decoration: const InputDecoration(
                            labelText: 'Hive',
                            border: OutlineInputBorder(),
                          ),
                          items: const [
                            DropdownMenuItem(
                              value: 'HKLM',
                              child: Text('HKLM (computer)'),
                            ),
                            DropdownMenuItem(
                              value: 'HKCU',
                              child: Text('HKCU (signed-in user)'),
                            ),
                          ],
                          onChanged: (value) {
                            if (value != null) {
                              _update(() => field.hive = value);
                            }
                          },
                        ),
                      ),
                      const SizedBox(width: 12),
                      Expanded(
                        child: DropdownButtonFormField<int>(
                          key: ValueKey('fieldView-$index-${field.view}'),
                          initialValue: field.view == 32 ? 32 : 64,
                          isExpanded: true,
                          decoration: const InputDecoration(
                            labelText: 'Registry view',
                            border: OutlineInputBorder(),
                          ),
                          items: const [
                            DropdownMenuItem(value: 64, child: Text('64-bit')),
                            DropdownMenuItem(value: 32, child: Text('32-bit')),
                          ],
                          onChanged: (value) {
                            if (value != null) {
                              _update(() => field.view = value);
                            }
                          },
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 12),
                  _ModelTextField(
                    label: 'Key path',
                    helper: r'For example SOFTWARE\Contoso',
                    value: field.path,
                    onChanged: (value) => _update(() => field.path = value),
                  ),
                  const SizedBox(height: 12),
                  _ModelTextField(
                    label: 'Value name',
                    helper: 'Leave empty to read the default value',
                    value: field.value,
                    onChanged: (value) => _update(() => field.value = value),
                  ),
                ],
              },
              const SizedBox(height: 12),
              _ModelTextField(
                label: 'Text if empty or missing',
                value: field.fallback,
                onChanged: (value) => _update(() => field.fallback = value),
              ),
            ],
          ),
        ),
      ),
    );
  }

  Widget _buildBlockSection(int index) {
    final block = _config.blocks[index];
    return _SectionCard(
      key: ObjectKey(block),
      title: 'Text block ${index + 1}',
      trailing: Row(
        mainAxisSize: MainAxisSize.min,
        children: [
          IconButton(
            tooltip: 'Move text block ${index + 1} up',
            onPressed: index == 0
                ? null
                : () => _update(() => _swap(_config.blocks, index, index - 1)),
            icon: const Icon(Icons.arrow_upward),
          ),
          IconButton(
            tooltip: 'Move text block ${index + 1} down',
            onPressed: index == _config.blocks.length - 1
                ? null
                : () => _update(() => _swap(_config.blocks, index, index + 1)),
            icon: const Icon(Icons.arrow_downward),
          ),
          IconButton(
            tooltip: 'Remove text block ${index + 1}',
            onPressed: () => _update(() => _config.blocks.removeAt(index)),
            icon: const Icon(Icons.delete_outline),
          ),
        ],
      ),
      children: [
        Wrap(
          spacing: 12,
          runSpacing: 12,
          children: [
            SizedBox(
              width: 240,
              child: DropdownButtonFormField<String>(
                key: ValueKey('blockAnchor-$index-${block.anchor}'),
                initialValue: wallpaperOverlayAnchors.containsKey(block.anchor)
                    ? block.anchor
                    : null,
                isExpanded: true,
                decoration: const InputDecoration(
                  labelText: 'Position',
                  border: OutlineInputBorder(),
                ),
                items: [
                  for (final entry in wallpaperOverlayAnchors.entries)
                    DropdownMenuItem(
                      value: entry.key,
                      child: Text(entry.value),
                    ),
                ],
                onChanged: (value) {
                  if (value != null) _update(() => block.anchor = value);
                },
              ),
            ),
            SizedBox(
              width: 240,
              child: DropdownButtonFormField<String>(
                key: ValueKey('blockAlign-$index-${block.align}'),
                initialValue:
                    wallpaperOverlayAlignments.containsKey(block.align)
                    ? block.align
                    : null,
                isExpanded: true,
                decoration: const InputDecoration(
                  labelText: 'Line alignment',
                  border: OutlineInputBorder(),
                ),
                items: [
                  for (final entry in wallpaperOverlayAlignments.entries)
                    DropdownMenuItem(
                      value: entry.key,
                      child: Text(entry.value),
                    ),
                ],
                onChanged: (value) {
                  if (value != null) _update(() => block.align = value);
                },
              ),
            ),
            SizedBox(
              width: 156,
              child: _NumberField(
                label: 'Offset X %',
                value: block.offsetX,
                min: -100,
                max: 100,
                onChanged: (value) => _update(() => block.offsetX = value),
              ),
            ),
            SizedBox(
              width: 156,
              child: _NumberField(
                label: 'Offset Y %',
                value: block.offsetY,
                min: -100,
                max: 100,
                onChanged: (value) => _update(() => block.offsetY = value),
              ),
            ),
            SizedBox(
              width: 156,
              child: _NumberField(
                label: 'Line spacing',
                value: block.lineSpacing,
                min: 0.5,
                max: 3,
                onChanged: (value) => _update(() => block.lineSpacing = value),
              ),
            ),
          ],
        ),
        const SizedBox(height: 4),
        Text(
          'Offsets are a percentage of the screen, measured inward from the '
          'chosen edge.',
          style: Theme.of(context).textTheme.bodySmall,
        ),
        const SizedBox(height: 12),
        for (var l = 0; l < block.lines.length; l++)
          _buildLineEditor(index, block, l),
        OutlinedButton.icon(
          onPressed: block.lines.length >= 64
              ? null
              : () => _update(
                  () => block.lines.add(
                    block.lines.isEmpty
                        ? OverlayLine(text: 'New text')
                        : (block.lines.last.copy()..text = 'New text'),
                  ),
                ),
          icon: const Icon(Icons.add),
          label: Text('Add line to block ${index + 1}'),
        ),
      ],
    );
  }

  Widget _buildLineEditor(int blockIndex, OverlayTextBlock block, int index) {
    final line = block.lines[index];
    final label = 'line ${index + 1} of block ${blockIndex + 1}';
    return Padding(
      key: ObjectKey(line),
      padding: const EdgeInsets.only(bottom: 16),
      child: DecoratedBox(
        decoration: BoxDecoration(
          border: Border.all(color: Theme.of(context).dividerColor),
          borderRadius: BorderRadius.circular(8),
        ),
        child: Padding(
          padding: const EdgeInsets.all(12),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Row(
                crossAxisAlignment: CrossAxisAlignment.start,
                children: [
                  Expanded(
                    child: _ModelTextField(
                      fieldKey: Key('designerLineText-$blockIndex-$index'),
                      label: 'Text (line ${index + 1})',
                      helper: 'Insert fields with the + button',
                      value: line.text,
                      onChanged: (value) => _update(() => line.text = value),
                    ),
                  ),
                  PopupMenuButton<String>(
                    tooltip: 'Insert a field into $label',
                    icon: const Icon(Icons.data_object),
                    enabled: _config.fields.isNotEmpty,
                    onSelected: (name) =>
                        _update(() => line.text = '${line.text}{$name}'),
                    itemBuilder: (context) => [
                      for (final field in _config.fields)
                        PopupMenuItem(
                          value: field.name,
                          child: Text('{${field.name}}'),
                        ),
                    ],
                  ),
                  IconButton(
                    tooltip: 'Move $label up',
                    onPressed: index == 0
                        ? null
                        : () => _update(
                            () => _swap(block.lines, index, index - 1),
                          ),
                    icon: const Icon(Icons.arrow_upward),
                  ),
                  IconButton(
                    tooltip: 'Remove $label',
                    onPressed: block.lines.length <= 1
                        ? null
                        : () => _update(() => block.lines.removeAt(index)),
                    icon: const Icon(Icons.delete_outline),
                  ),
                ],
              ),
              const SizedBox(height: 12),
              Wrap(
                spacing: 12,
                runSpacing: 12,
                crossAxisAlignment: WrapCrossAlignment.center,
                children: [
                  SizedBox(
                    width: 200,
                    child: _ModelTextField(
                      label: 'Font',
                      value: line.font,
                      onChanged: (value) => _update(() => line.font = value),
                    ),
                  ),
                  SizedBox(
                    width: 140,
                    child: _NumberField(
                      label: 'Size %',
                      value: line.size,
                      min: 0.5,
                      max: 50,
                      onChanged: (value) => _update(() => line.size = value),
                    ),
                  ),
                  FilterChip(
                    label: const Text('Bold'),
                    selected: line.bold,
                    onSelected: (value) => _update(() => line.bold = value),
                  ),
                  FilterChip(
                    label: const Text('Italic'),
                    selected: line.italic,
                    onSelected: (value) => _update(() => line.italic = value),
                  ),
                ],
              ),
              const SizedBox(height: 12),
              _ColorField(
                label: 'Text color',
                value: line.fill,
                onChanged: (value) => _update(() => line.fill = value),
              ),
              const SizedBox(height: 8),
              SwitchListTile(
                contentPadding: EdgeInsets.zero,
                title: const Text('Outline'),
                value: line.outline != null,
                onChanged: (value) => _update(() {
                  line.outline = value ? '#000000' : null;
                  if (value && line.outlineWidth == 0) line.outlineWidth = 2;
                }),
              ),
              if (line.outline != null)
                Wrap(
                  spacing: 12,
                  runSpacing: 12,
                  children: [
                    SizedBox(
                      width: 320,
                      child: _ColorField(
                        label: 'Outline color',
                        value: line.outline!,
                        onChanged: (value) =>
                            _update(() => line.outline = value),
                      ),
                    ),
                    SizedBox(
                      width: 160,
                      child: _NumberField(
                        label: 'Outline px',
                        helper: 'At 1080p',
                        value: line.outlineWidth,
                        min: 0,
                        max: 20,
                        onChanged: (value) =>
                            _update(() => line.outlineWidth = value),
                      ),
                    ),
                  ],
                ),
            ],
          ),
        ),
      ),
    );
  }

  static void _swap<T>(List<T> list, int a, int b) {
    final item = list[a];
    list[a] = list[b];
    list[b] = item;
  }

  Widget _buildPreview(BuildContext context) {
    final theme = Theme.of(context);
    final bytes = _previewBytes;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Wrap(
          spacing: 12,
          runSpacing: 12,
          crossAxisAlignment: WrapCrossAlignment.center,
          children: [
            SizedBox(
              width: 280,
              child: DropdownButtonFormField<(int, int)>(
                key: const Key('designerPreviewSize'),
                initialValue: _previewSize,
                isExpanded: true,
                decoration: const InputDecoration(
                  labelText: 'Preview screen size',
                  border: OutlineInputBorder(),
                ),
                items: [
                  for (final size in _previewSizes)
                    DropdownMenuItem(
                      value: size,
                      child: Text('${size.$1} × ${size.$2}'),
                    ),
                ],
                onChanged: (value) {
                  if (value == null) return;
                  setState(() => _previewSize = value);
                  _schedulePreview(immediate: true);
                },
              ),
            ),
            SizedBox(
              width: 260,
              child: _ModelTextField(
                fieldKey: const Key('designerSampleUserName'),
                label: 'Sample user name',
                helper: 'Empty uses your own',
                value: _sampleUserName,
                onChanged: (value) {
                  setState(() => _sampleUserName = value);
                  _schedulePreview();
                },
              ),
            ),
            OutlinedButton.icon(
              onPressed: _rendering
                  ? null
                  : () => _schedulePreview(immediate: true),
              icon: const Icon(Icons.refresh),
              label: const Text('Refresh preview'),
            ),
          ],
        ),
        const SizedBox(height: 12),
        Semantics(
          liveRegion: true,
          child: Row(
            children: [
              if (_rendering)
                const SizedBox(
                  width: 16,
                  height: 16,
                  child: CircularProgressIndicator(strokeWidth: 2),
                )
              else
                Icon(
                  _previewErrors.isNotEmpty
                      ? Icons.error_outline
                      : Icons.check_circle_outline,
                  size: 18,
                ),
              const SizedBox(width: 8),
              Expanded(
                child: Text(
                  _previewStatus,
                  key: const Key('designerPreviewStatus'),
                ),
              ),
            ],
          ),
        ),
        const SizedBox(height: 12),
        AspectRatio(
          aspectRatio: _previewSize.$1 / _previewSize.$2,
          child: DecoratedBox(
            decoration: BoxDecoration(
              border: Border.all(color: theme.dividerColor),
              color: theme.colorScheme.surfaceContainerHighest,
            ),
            child: bytes == null
                ? Center(
                    child: Text(
                      'The preview appears here.',
                      style: theme.textTheme.bodyMedium,
                    ),
                  )
                : Image.memory(
                    bytes,
                    key: const Key('designerPreviewImage'),
                    fit: BoxFit.contain,
                    gaplessPlayback: true,
                    semanticLabel:
                        'Wallpaper preview at ${_previewSize.$1} by ${_previewSize.$2}',
                  ),
          ),
        ),
        const SizedBox(height: 8),
        Text(
          'Drawn by the same renderer the target computers use, with values '
          'read on this PC. Other monitors show the same image, filled.',
          style: theme.textTheme.bodySmall,
        ),
        for (final error in _previewErrors)
          Padding(
            padding: const EdgeInsets.only(top: 8),
            child: Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Icon(Icons.error_outline, color: theme.colorScheme.error),
                const SizedBox(width: 8),
                Expanded(child: SelectableText('Error: $error')),
              ],
            ),
          ),
        for (final warning in _previewWarnings)
          Padding(
            padding: const EdgeInsets.only(top: 8),
            child: Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                const Icon(Icons.warning_amber_outlined),
                const SizedBox(width: 8),
                Expanded(child: SelectableText('Warning: $warning')),
              ],
            ),
          ),
      ],
    );
  }
}

///////////////////////////////////////////////////////////////////////////////
// Small editing widgets
///////////////////////////////////////////////////////////////////////////////

class _SectionCard extends StatelessWidget {
  const _SectionCard({
    required this.title,
    required this.children,
    this.subtitle,
    this.trailing,
    super.key,
  });

  final String title;
  final String? subtitle;
  final Widget? trailing;
  final List<Widget> children;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    return Card(
      margin: const EdgeInsets.only(bottom: 16),
      child: Padding(
        padding: const EdgeInsets.all(16),
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Row(
              children: [
                Expanded(
                  child: Semantics(
                    header: true,
                    child: Text(title, style: theme.textTheme.titleMedium),
                  ),
                ),
                ?trailing,
              ],
            ),
            if (subtitle != null) ...[
              const SizedBox(height: 4),
              Text(subtitle!, style: theme.textTheme.bodySmall),
            ],
            const SizedBox(height: 12),
            ...children,
          ],
        ),
      ),
    );
  }
}

/// A text field that keeps its own controller in sync with a model value,
/// so edits made elsewhere (such as inserting a field) show up here.
class _ModelTextField extends StatefulWidget {
  const _ModelTextField({
    required this.label,
    required this.value,
    required this.onChanged,
    this.helper,
    this.errorText,
    this.fieldKey,
    this.keyboardType,
  });

  final String label;
  final String value;
  final ValueChanged<String> onChanged;
  final String? helper;
  final String? errorText;
  final Key? fieldKey;
  final TextInputType? keyboardType;

  @override
  State<_ModelTextField> createState() => _ModelTextFieldState();
}

class _ModelTextFieldState extends State<_ModelTextField> {
  late final TextEditingController _controller = TextEditingController(
    text: widget.value,
  );

  @override
  void didUpdateWidget(covariant _ModelTextField oldWidget) {
    super.didUpdateWidget(oldWidget);
    if (widget.value != _controller.text && widget.value != oldWidget.value) {
      _controller.value = TextEditingValue(
        text: widget.value,
        selection: TextSelection.collapsed(offset: widget.value.length),
      );
    }
  }

  @override
  void dispose() {
    _controller.dispose();
    super.dispose();
  }

  @override
  Widget build(BuildContext context) {
    return TextField(
      key: widget.fieldKey,
      controller: _controller,
      keyboardType: widget.keyboardType,
      onChanged: widget.onChanged,
      decoration: InputDecoration(
        labelText: widget.label,
        helperText: widget.helper,
        helperMaxLines: 2,
        errorText: widget.errorText,
        errorMaxLines: 2,
        border: const OutlineInputBorder(),
      ),
    );
  }
}

class _NumberField extends StatefulWidget {
  const _NumberField({
    required this.label,
    required this.value,
    required this.min,
    required this.max,
    required this.onChanged,
    this.helper,
  });

  final String label;
  final double value;
  final double min;
  final double max;
  final ValueChanged<double> onChanged;
  final String? helper;

  @override
  State<_NumberField> createState() => _NumberFieldState();
}

class _NumberFieldState extends State<_NumberField> {
  String? _error;

  static String _format(double value) => value == value.roundToDouble()
      ? value.toStringAsFixed(0)
      : value.toString();

  @override
  Widget build(BuildContext context) {
    return _ModelTextField(
      label: widget.label,
      helper: widget.helper,
      value: _format(widget.value),
      errorText: _error,
      keyboardType: const TextInputType.numberWithOptions(
        decimal: true,
        signed: true,
      ),
      onChanged: (text) {
        final parsed = double.tryParse(text.trim());
        final valid =
            parsed != null && parsed >= widget.min && parsed <= widget.max;
        setState(() {
          _error = valid
              ? null
              : 'Enter ${_format(widget.min)} to ${_format(widget.max)}';
        });
        if (valid) widget.onChanged(parsed);
      },
    );
  }
}

class _ColorField extends StatefulWidget {
  const _ColorField({
    required this.label,
    required this.value,
    required this.onChanged,
    this.fieldKey,
  });

  final String label;
  final String value;
  final ValueChanged<String> onChanged;
  final Key? fieldKey;

  @override
  State<_ColorField> createState() => _ColorFieldState();
}

class _ColorFieldState extends State<_ColorField> {
  String? _error;

  static Color? _parse(String value) {
    if (!isWallpaperOverlayColor(value)) return null;
    var digits = value.substring(1);
    if (digits.length == 6) digits = 'FF$digits';
    return Color(int.parse(digits, radix: 16));
  }

  @override
  Widget build(BuildContext context) {
    final color = _parse(widget.value);
    final name = _presetColors[widget.value.toUpperCase()];
    return Row(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        Semantics(
          label:
              '${widget.label} swatch: ${name ?? widget.value.toUpperCase()}',
          child: Container(
            width: 48,
            height: 48,
            decoration: BoxDecoration(
              color: color ?? Colors.transparent,
              border: Border.all(color: Theme.of(context).colorScheme.outline),
              borderRadius: BorderRadius.circular(6),
            ),
            child: color == null
                ? const Icon(Icons.help_outline, size: 20)
                : null,
          ),
        ),
        const SizedBox(width: 12),
        Expanded(
          child: _ModelTextField(
            fieldKey: widget.fieldKey,
            label: widget.label,
            helper: name ?? '#RRGGBB or #AARRGGBB',
            value: widget.value,
            errorText: _error,
            onChanged: (text) {
              final trimmed = text.trim();
              final valid = isWallpaperOverlayColor(trimmed);
              setState(() => _error = valid ? null : 'Use #RRGGBB');
              if (valid) widget.onChanged(trimmed.toUpperCase());
            },
          ),
        ),
        PopupMenuButton<String>(
          tooltip: 'Choose a preset ${widget.label.toLowerCase()}',
          icon: const Icon(Icons.palette_outlined),
          onSelected: (value) {
            setState(() => _error = null);
            widget.onChanged(value);
          },
          itemBuilder: (context) => [
            for (final entry in _presetColors.entries)
              PopupMenuItem(
                value: entry.key,
                child: Row(
                  children: [
                    Container(
                      width: 20,
                      height: 20,
                      decoration: BoxDecoration(
                        color: _parse(entry.key),
                        border: Border.all(
                          color: Theme.of(context).colorScheme.outline,
                        ),
                      ),
                    ),
                    const SizedBox(width: 12),
                    Text('${entry.value} (${entry.key})'),
                  ],
                ),
              ),
          ],
        ),
      ],
    );
  }
}
