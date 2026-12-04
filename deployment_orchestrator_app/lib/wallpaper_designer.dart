// Wallpaper designer: edits a Wallpaper Overlay profile (wallpaper_overlay.json
// plus an optional background image) with a live preview.
//
// The preview is drawn by the same PowerShell renderer the target computers
// run (in its read-only preview mode), so what you see is what deploys.

import 'dart:async';
import 'dart:io';
import 'dart:math' as math;
import 'dart:ui' as ui;

import 'package:file_selector/file_selector.dart';
import 'package:flutter/gestures.dart';
import 'package:material_ui/material_ui.dart';
import 'package:flutter/services.dart';

import 'native_orchestrator.dart';
import 'registry_browser.dart';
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

const _defaultPreviewSize = (1920, 1080);

/// Screen shapes the preview can be drawn at. Layouts are in percentages of
/// the screen, so only the shape matters; each is drawn 1080 pixels tall.
const _previewSizes = <(int, int), String>{
  (1920, 1080): '16:9',
  (1728, 1080): '16:10',
  (2520, 1080): '21:9',
  (1440, 1080): '4:3',
};

/// How many edits Undo can step back through.
const _maxUndoSteps = 100;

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
  (int, int) _previewSize = _defaultPreviewSize;
  String _sampleUserName = '';

  // "Test read on this PC" results.
  bool _resolving = false;
  Map<String, String>? _resolvedValues;
  List<String> _resolveMessages = const [];

  // Drag and resize on the preview. Bounds are in pixels of the rendered
  // preview (_boundsSize), keyed by block identity.
  int _layoutGeneration = 0;
  final Map<OverlayTextBlock, OverlayBlockBounds> _blockBounds = Map.identity();
  (int, int)? _boundsSize;
  OverlayTextBlock? _selectedBlock;
  OverlayTextBlock? _hoveredBlock;
  _BlockDrag? _drag;
  // Alignment guides shown while dragging, in pixels of the rendered preview.
  double? _guideX;
  double? _guideY;
  bool _wideLayout = false;
  bool _showOutlines = true;

  // Eyedropper: click the preview to read a pixel's color. The preview is
  // decoded once per render, when the eyedropper is first used on it.
  bool _eyedropper = false;
  Uint8List? _pixelsSource;
  Future<_PreviewPixels?>? _pixels;
  Offset? _eyedropperHover;
  Color? _eyedropperHoverColor;
  Color? _pickedColor;
  final Map<OverlayTextBlock, FocusNode> _blockFocusNodes = Map.identity();
  final ScrollController _editorScroll = ScrollController();

  // Editor cards the admin collapsed: text blocks, or these two sections.
  // Fields are set up once and rarely touched, so that card starts closed.
  static final Object _backgroundSection = Object();
  static final Object _fieldsSection = Object();
  final Set<Object> _collapsed = Set.identity()..add(_fieldsSection);

  bool _isOpen(Object card) => !_collapsed.contains(card);

  void _setOpen(Object card, bool open) => setState(() {
    if (open) {
      _collapsed.remove(card);
    } else {
      _collapsed.add(card);
    }
  });

  // Undo and redo. Each entry is a copy of the whole layout before an edit.
  final List<WallpaperOverlayConfig> _undoStack = [];
  final List<WallpaperOverlayConfig> _redoStack = [];
  Object? _historyKey;
  DateTime _historyTime = DateTime.fromMillisecondsSinceEpoch(0);

  // Typing directly in the preview.
  OverlayTextBlock? _editingBlock;
  _BlockTextController? _editController;
  final FocusNode _editFocus = FocusNode(debugLabel: 'wallpaper text editor');

  // Registry key text as the admin typed or pasted it, and any problem with it.
  final Map<OverlayField, String> _registryKeyText = Map.identity();
  final Map<OverlayField, String?> _registryKeyErrors = Map.identity();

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
    for (final node in _blockFocusNodes.values) {
      node.dispose();
    }
    _editController?.dispose();
    _editFocus.dispose();
    _editorScroll.dispose();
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
      _layoutGeneration++;
      _blockBounds.clear();
      _selectedBlock = null;
      _hoveredBlock = null;
      _drag = null;
      _editingBlock = null;
      _resolvedValues = null;
      _resolveMessages = const [];
      _undoStack.clear();
      _redoStack.clear();
      _historyKey = null;
      _collapsed
        ..clear()
        ..add(_fieldsSection);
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

  /// Applies an edit to the layout, records it for Undo, and redraws the
  /// preview. Edits with the same [coalesce] key in quick succession (typing
  /// in one box, a run of arrow-key nudges) undo as one step; text typed in a
  /// box is grouped automatically.
  void _update(VoidCallback change, {Object? coalesce}) {
    _recordHistory(coalesce: coalesce ?? _typingTarget());
    setState(() {
      change();
      _dirty = true;
      _layoutGeneration++;
    });
    _schedulePreview();
  }

  /// The focused text box, if the admin is typing in one.
  static Object? _typingTarget() {
    final focus = FocusManager.instance.primaryFocus;
    final context = focus?.context;
    if (context == null) return null;
    if (context.widget is EditableText ||
        context.findAncestorStateOfType<EditableTextState>() != null) {
      return focus;
    }
    return null;
  }

  void _recordHistory({Object? coalesce}) {
    final now = DateTime.now();
    if (coalesce != null &&
        identical(coalesce, _historyKey) &&
        now.difference(_historyTime) < const Duration(seconds: 2)) {
      _historyTime = now;
      return;
    }
    _undoStack.add(_config.copy());
    if (_undoStack.length > _maxUndoSteps) _undoStack.removeAt(0);
    _redoStack.clear();
    _historyKey = coalesce;
    _historyTime = now;
  }

  bool get _canUndo => _undoStack.isNotEmpty && _drag == null;
  bool get _canRedo => _redoStack.isNotEmpty && _drag == null;

  void _undo() {
    if (!_canUndo) return;
    _redoStack.add(_config.copy());
    _restore(_undoStack.removeLast());
  }

  void _redo() {
    if (!_canRedo) return;
    _undoStack.add(_config.copy());
    _restore(_redoStack.removeLast());
  }

  /// Puts back an earlier copy of the layout. Blocks are matched by position
  /// in the list, so the same block stays selected and keeps its box until
  /// the preview is redrawn.
  void _restore(WallpaperOverlayConfig snapshot) {
    _stopEditing(render: false);
    final selectedIndex = _indexOf(_selectedBlock);
    final oldBounds = [for (final block in _config.blocks) _blockBounds[block]];
    setState(() {
      _config = snapshot;
      _blockBounds.clear();
      for (var i = 0; i < oldBounds.length && i < _config.blocks.length; i++) {
        final bounds = oldBounds[i];
        if (bounds != null) _blockBounds[_config.blocks[i]] = bounds;
      }
      _selectedBlock =
          selectedIndex >= 0 && selectedIndex < _config.blocks.length
          ? _config.blocks[selectedIndex]
          : null;
      _hoveredBlock = null;
      _registryKeyText.clear();
      _registryKeyErrors.clear();
      _historyKey = null;
      _dirty = true;
      _layoutGeneration++;
    });
    final selected = _selectedBlock;
    if (selected != null) _focusNodeFor(selected).requestFocus();
    _schedulePreview(immediate: true);
  }

  int _indexOf(OverlayTextBlock? block) => block == null
      ? -1
      : _config.blocks.indexWhere((candidate) => identical(candidate, block));

  void _deleteBlock(OverlayTextBlock block) {
    if (identical(block, _editingBlock)) _stopEditing(render: false);
    _update(() {
      _config.blocks.removeWhere((candidate) => identical(candidate, block));
      _blockBounds.remove(block);
      if (identical(_selectedBlock, block)) _selectedBlock = null;
      if (identical(_hoveredBlock, block)) _hoveredBlock = null;
    });
  }

  /// Adds a copy of [block] just after it, nudged down and right so both
  /// are visible, and selects the copy.
  void _duplicateBlock(OverlayTextBlock block) {
    if (_config.blocks.length >= 32) return;
    final index = _indexOf(block);
    if (index < 0) return;
    final copy = block.copy();
    final bounds = _blockBounds[block];
    final size = _boundsSize;
    _update(() {
      if (bounds != null && size != null) {
        final screenWidth = size.$1.toDouble();
        final screenHeight = size.$2.toDouble();
        final moved = bounds.translate(screenWidth * 0.02, screenHeight * 0.03);
        placeOverlayBlock(
          copy,
          left: moved.left,
          top: moved.top,
          width: moved.width,
          height: moved.height,
          screenWidth: screenWidth,
          screenHeight: screenHeight,
          custom: true,
        );
        _blockBounds[copy] = moved;
      }
      _config.blocks.insert(index + 1, copy);
      _selectedBlock = copy;
    });
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (!mounted) return;
      _focusNodeFor(copy).requestFocus();
      _revealCard(copy);
    });
  }

  void _addBlock() {
    if (_config.blocks.length >= 32) return;
    final block = OverlayTextBlock();
    _update(() {
      _config.blocks.add(block);
      _selectedBlock = block;
    });
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (mounted) _revealCard(block);
    });
  }

  ///////////////////////////////////////////////////////////////////////////
  // Drag, resize and keyboard nudging on the preview
  ///////////////////////////////////////////////////////////////////////////

  OverlayBlockBounds? _boundsFor(OverlayTextBlock block) {
    final drag = _drag;
    if (drag != null && identical(drag.block, block)) {
      return drag.current ?? drag.start;
    }
    return _blockBounds[block];
  }

  FocusNode _focusNodeFor(OverlayTextBlock block) => _blockFocusNodes
      .putIfAbsent(block, () => FocusNode(debugLabel: 'wallpaper block'));

  /// Selects [block]. With [reveal], its card in the editor is expanded and
  /// scrolled into view, as picking a layer does in a design tool.
  void _selectBlock(
    OverlayTextBlock block, {
    bool reveal = true,
    bool focus = true,
  }) {
    setState(() {
      _selectedBlock = block;
      if (reveal) _collapsed.remove(block);
    });
    if (focus) _focusNodeFor(block).requestFocus();
    if (reveal) {
      // Scroll after the frame, once the card shows as selected and expanded.
      WidgetsBinding.instance.addPostFrameCallback((_) {
        if (mounted && identical(_selectedBlock, block)) _revealCard(block);
      });
    }
  }

  /// Scrolls the editor so [block]'s card header is in view. A card whose
  /// header is already comfortably visible is left where it is.
  void _revealCard(OverlayTextBlock block) {
    // In the narrow layout the preview scrolls with the editor, so moving to
    // the card would move the preview away from under the pointer.
    if (!_wideLayout) return;
    final cardContext = GlobalObjectKey(block).currentContext;
    final card = cardContext?.findRenderObject();
    if (cardContext == null || card is! RenderBox || !card.attached) return;
    final scrollable = Scrollable.maybeOf(cardContext);
    final viewport = scrollable?.context.findRenderObject();
    if (scrollable == null || viewport is! RenderBox) return;
    final top = card.localToGlobal(Offset.zero, ancestor: viewport).dy;
    final visibleHeight = viewport.size.height;
    if (top >= 0 && top <= visibleHeight - 160) return;
    // Put the card's header just below the top of the editor. (Cards can be
    // taller than the editor, so this is worked out here rather than with
    // Scrollable.ensureVisible's alignment.)
    final position = scrollable.position;
    final target = (position.pixels + top - 12).clamp(
      position.minScrollExtent,
      position.maxScrollExtent,
    );
    unawaited(
      position.animateTo(
        target,
        duration: const Duration(milliseconds: 250),
        curve: Curves.easeOutCubic,
      ),
    );
  }

  /// Starts typing in the preview, like editing a text box in PowerPoint. The
  /// preview is redrawn without this block, so the text is typed over the
  /// real background.
  void _startEditing(OverlayTextBlock block) {
    if (_drag != null || _blockBounds[block] == null) return;
    if (identical(_editingBlock, block)) return;
    _stopEditing(render: false);
    final controller = _BlockTextController(block);
    controller.selection = TextSelection.collapsed(
      offset: controller.text.length,
    );
    setState(() {
      _editingBlock = block;
      _editController = controller;
      _selectedBlock = block;
      _layoutGeneration++;
    });
    _schedulePreview(immediate: true);
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (mounted && identical(_editingBlock, block)) {
        _editFocus.requestFocus();
      }
    });
  }

  void _stopEditing({bool render = true}) {
    final block = _editingBlock;
    if (block == null) return;
    final controller = _editController;
    setState(() {
      _editingBlock = null;
      _editController = null;
      _layoutGeneration++;
    });
    // The text field still uses the controller until the next frame.
    WidgetsBinding.instance.addPostFrameCallback((_) => controller?.dispose());
    if (render) {
      if (_config.blocks.any((b) => identical(b, block))) {
        _focusNodeFor(block).requestFocus();
      }
      _schedulePreview(immediate: true);
    }
  }

  void _onInlineTextChanged(String text) {
    final block = _editingBlock;
    if (block == null) return;
    _setBlockText(block, text);
  }

  /// Applies a Position choice. A preset snaps the block to that edge or the
  /// center (a block coming from Custom starts flush, with offsets 0).
  /// Custom keeps the block exactly where it is.
  void _setAnchor(OverlayTextBlock block, String anchor) {
    if (anchor == block.anchor) return;
    final bounds = _blockBounds[block];
    final size = _boundsSize;
    _update(() {
      if (anchor == wallpaperOverlayCustomAnchor) {
        if (bounds != null && size != null) {
          placeOverlayBlock(
            block,
            left: bounds.left,
            top: bounds.top,
            width: bounds.width,
            height: bounds.height,
            screenWidth: size.$1.toDouble(),
            screenHeight: size.$2.toDouble(),
            custom: true,
          );
        } else {
          block.anchor = anchor;
        }
        return;
      }
      if (block.anchor == wallpaperOverlayCustomAnchor) {
        block.offsetX = 0;
        block.offsetY = 0;
      }
      block.anchor = anchor;
      _blockBounds.remove(block);
    });
  }

  /// Applies a line alignment. A custom block stays where it is on screen;
  /// only the point its offsets describe moves to the new edge.
  void _setAlign(OverlayTextBlock block, String align) {
    final bounds = _blockBounds[block];
    final size = _boundsSize;
    _update(() {
      block.align = align;
      if (block.anchor == wallpaperOverlayCustomAnchor &&
          bounds != null &&
          size != null) {
        placeOverlayBlock(
          block,
          left: bounds.left,
          top: bounds.top,
          width: bounds.width,
          height: bounds.height,
          screenWidth: size.$1.toDouble(),
          screenHeight: size.$2.toDouble(),
        );
      }
    });
  }

  /// Where in the block's box (0 = left/top, 1 = right/bottom) the point it
  /// is placed by sits.
  static (double, double) _anchorFractions(OverlayTextBlock block) {
    final anchor = block.anchor;
    if (anchor == wallpaperOverlayCustomAnchor) {
      final fx = switch (block.align) {
        'right' => 1.0,
        'center' => 0.5,
        _ => 0.0,
      };
      return (fx, 0.0);
    }
    final fx = anchor.endsWith('Left')
        ? 0.0
        : anchor.endsWith('Right')
        ? 1.0
        : 0.5;
    final fy = anchor.startsWith('top')
        ? 0.0
        : anchor.startsWith('bottom')
        ? 1.0
        : 0.5;
    return (fx, fy);
  }

  void _startDrag(OverlayTextBlock block, {Alignment? corner}) {
    // One drag at a time: a second pointer must not take over the selection.
    if (_drag != null) return;
    final start = _blockBounds[block];
    if (start == null || identical(block, _editingBlock)) return;
    _focusNodeFor(block).requestFocus();
    setState(() {
      _selectedBlock = block;
      _drag = _BlockDrag(
        block: block,
        start: start,
        corner: corner,
        lines: [for (final line in block.lines) (line.size, line.outlineWidth)],
      );
    });
  }

  void _updateDrag(Offset displayDelta, double scale) {
    final drag = _drag;
    final size = _boundsSize;
    if (drag == null || size == null || scale <= 0) return;
    drag.delta += displayDelta / scale;
    final screenWidth = size.$1.toDouble();
    final screenHeight = size.$2.toDouble();
    // The whole drag is one Undo step, recorded once it actually moves.
    if (!drag.recorded) {
      _recordHistory();
      drag.recorded = true;
    }
    setState(() {
      if (drag.corner == null) {
        _applyMove(drag, screenWidth, screenHeight, scale);
      } else {
        _applyResize(drag, screenWidth, screenHeight);
      }
      _dirty = true;
      _layoutGeneration++;
    });
  }

  void _applyMove(
    _BlockDrag drag,
    double screenWidth,
    double screenHeight,
    double scale,
  ) {
    final start = drag.start;
    var left = start.left + drag.delta.dx;
    var top = start.top + drag.delta.dy;
    double? guideX;
    double? guideY;
    // Smart guides: snap the block's edges or center to the screen's center,
    // a 2.5% margin from each edge (the bottom one above the taskbar), and
    // the edges and centers of the other blocks. Hold Alt to place freely.
    if (!HardwareKeyboard.instance.isAltPressed) {
      final threshold = 8 / scale;
      final xTargets = <double>[
        screenWidth / 2,
        screenWidth * 0.025,
        screenWidth * 0.975,
      ];
      final yTargets = <double>[
        screenHeight / 2,
        screenHeight * 0.025,
        screenHeight * (0.975 - wallpaperOverlayTaskbarFraction),
      ];
      for (final entry in _blockBounds.entries) {
        if (identical(entry.key, drag.block)) continue;
        final other = entry.value;
        xTargets.addAll([
          other.left,
          other.left + other.width / 2,
          other.right,
        ]);
        yTargets.addAll([
          other.top,
          other.top + other.height / 2,
          other.bottom,
        ]);
      }
      // The closest target to the block's start edge, center or end edge:
      // (guide position, how far to move the block onto it).
      (double, double)? best(double start, double size, List<double> targets) {
        (double, double)? found;
        for (final fraction in const [0.0, 0.5, 1.0]) {
          final edge = start + size * fraction;
          for (final target in targets) {
            final shift = target - edge;
            if (shift.abs() < threshold &&
                (found == null || shift.abs() < found.$2.abs())) {
              found = (target, shift);
            }
          }
        }
        return found;
      }

      final snapX = best(left, start.width, xTargets);
      if (snapX != null) {
        left += snapX.$2;
        guideX = snapX.$1;
      }
      final snapY = best(top, start.height, yTargets);
      if (snapY != null) {
        top += snapY.$2;
        guideY = snapY.$1;
      }
    }
    _guideX = guideX;
    _guideY = guideY;
    drag.current = OverlayBlockBounds(
      left: left,
      top: top,
      width: start.width,
      height: start.height,
    );
    placeOverlayBlock(
      drag.block,
      left: left,
      top: top,
      width: start.width,
      height: start.height,
      screenWidth: screenWidth,
      screenHeight: screenHeight,
      custom: true,
    );
  }

  void _applyResize(_BlockDrag drag, double screenWidth, double screenHeight) {
    final start = drag.start;
    final corner = drag.corner!;
    final block = drag.block;
    // Scale from the sizes at the start of the drag, so rounding never drifts.
    for (var i = 0; i < block.lines.length && i < drag.lines.length; i++) {
      block.lines[i].size = drag.lines[i].$1;
      block.lines[i].outlineWidth = drag.lines[i].$2;
    }
    final ratios = <double>[
      if (start.width > 1)
        (start.width + corner.x * drag.delta.dx) / start.width,
      if (start.height > 1)
        (start.height + corner.y * drag.delta.dy) / start.height,
    ];
    if (ratios.isEmpty) return;
    final factor = scaleOverlayBlock(
      block,
      ratios.reduce((a, b) => a + b) / ratios.length,
    );
    final width = start.width * factor;
    final height = start.height * factor;
    // The opposite corner stays put.
    final left = corner.x > 0 ? start.left : start.right - width;
    final top = corner.y > 0 ? start.top : start.bottom - height;
    drag.current = OverlayBlockBounds(
      left: left,
      top: top,
      width: width,
      height: height,
    );
    placeOverlayBlock(
      block,
      left: left,
      top: top,
      width: width,
      height: height,
      screenWidth: screenWidth,
      screenHeight: screenHeight,
      custom: true,
    );
  }

  void _endDrag() {
    final drag = _drag;
    if (drag == null) return;
    final moved = drag.current;
    setState(() {
      if (moved != null) _blockBounds[drag.block] = moved;
      _drag = null;
      _guideX = null;
      _guideY = null;
    });
    if (moved != null) _schedulePreview(immediate: true);
  }

  KeyEventResult _onBlockKey(OverlayTextBlock block, KeyEvent event) {
    if (event is! KeyDownEvent && event is! KeyRepeatEvent) {
      return KeyEventResult.ignored;
    }
    final key = event.logicalKey;
    if (key == LogicalKeyboardKey.escape) {
      setState(() => _selectedBlock = null);
      return KeyEventResult.handled;
    }
    if (key == LogicalKeyboardKey.enter ||
        key == LogicalKeyboardKey.numpadEnter ||
        key == LogicalKeyboardKey.f2) {
      _startEditing(block);
      return KeyEventResult.handled;
    }
    if (_drag == null &&
        (key == LogicalKeyboardKey.delete ||
            key == LogicalKeyboardKey.backspace)) {
      _deleteBlock(block);
      return KeyEventResult.handled;
    }
    if (_drag == null &&
        key == LogicalKeyboardKey.keyD &&
        HardwareKeyboard.instance.isControlPressed) {
      _duplicateBlock(block);
      return KeyEventResult.handled;
    }
    final bounds = _blockBounds[block];
    final size = _boundsSize;
    if (bounds == null || size == null || _drag != null) {
      return KeyEventResult.ignored;
    }
    final screenWidth = size.$1.toDouble();
    final screenHeight = size.$2.toDouble();
    // 0.1% of the screen per press, or 1% with Shift.
    final step = HardwareKeyboard.instance.isShiftPressed ? 1.0 : 0.1;
    var dx = 0.0;
    var dy = 0.0;
    double? scale;
    if (key == LogicalKeyboardKey.arrowLeft) {
      dx = -step;
    } else if (key == LogicalKeyboardKey.arrowRight) {
      dx = step;
    } else if (key == LogicalKeyboardKey.arrowUp) {
      dy = -step;
    } else if (key == LogicalKeyboardKey.arrowDown) {
      dy = step;
    } else if (key == LogicalKeyboardKey.equal ||
        key == LogicalKeyboardKey.add ||
        key == LogicalKeyboardKey.numpadAdd) {
      scale = 1.05;
    } else if (key == LogicalKeyboardKey.minus ||
        key == LogicalKeyboardKey.numpadSubtract) {
      scale = 1 / 1.05;
    } else {
      return KeyEventResult.ignored;
    }
    _update(() {
      var next = bounds.translate(
        dx / 100 * screenWidth,
        dy / 100 * screenHeight,
      );
      if (scale != null) {
        // Resize around the point the block is placed by (its anchor edge or
        // center), so a block at a preset position stays at that position.
        final used = scaleOverlayBlock(block, scale);
        final width = bounds.width * used;
        final height = bounds.height * used;
        final (fx, fy) = _anchorFractions(block);
        next = OverlayBlockBounds(
          left: bounds.left + fx * (bounds.width - width),
          top: bounds.top + fy * (bounds.height - height),
          width: width,
          height: height,
        );
      }
      placeOverlayBlock(
        block,
        left: next.left,
        top: next.top,
        width: next.width,
        height: next.height,
        screenWidth: screenWidth,
        screenHeight: screenHeight,
        // Nudging moves the block off its preset; resizing keeps it.
        custom: scale == null,
      );
      _blockBounds[block] = next;
      // A run of presses undoes as one step.
    }, coalesce: scale == null ? _focusNodeFor(block) : block);
    return KeyEventResult.handled;
  }

  void _schedulePreview({bool immediate = false}) {
    _previewTimer?.cancel();
    _previewTimer = Timer(
      // Renders take about a tenth of a second once the preview server is
      // running, so only a short pause in typing is needed.
      immediate ? Duration.zero : const Duration(milliseconds: 200),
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
      final generation = _layoutGeneration;
      // The block being typed in the preview is left out, so its text is
      // typed over the real background.
      final editing = _editingBlock;
      final renderedBlocks = [
        for (final block in _config.blocks)
          if (!identical(block, editing)) block,
      ];
      final renderConfig = _config.copy();
      final editingIndex = _config.blocks.indexWhere(
        (block) => identical(block, editing),
      );
      if (editingIndex >= 0) renderConfig.blocks.removeAt(editingIndex);
      final renderedSize = _previewSize;
      final result = await _renderer.renderPreview(
        config: renderConfig,
        assetDirectory: _folder?.path ?? widget.projectRoot,
        width: renderedSize.$1,
        height: renderedSize.$2,
        sampleValues: _sampleValues,
      );
      Uint8List? bytes;
      if (result.success && result.imagePath != null) {
        bytes = await File(result.imagePath!).readAsBytes();
      }
      if (!mounted) return;
      // A layout edited while this render ran (for example by dragging) gets
      // its own render; showing this one would jump the text back.
      final current =
          generation == _layoutGeneration &&
          renderedSize == _previewSize &&
          _drag == null;
      setState(() {
        if (!current) {
          _previewStatus = _drag != null
              ? 'Release to update the preview.'
              : 'Rendering preview…';
          return;
        }
        if (bytes != null) {
          _previewBytes = bytes;
          final editingBounds = editing == null ? null : _blockBounds[editing];
          _blockBounds.clear();
          if (editing != null && editingBounds != null) {
            _blockBounds[editing] = editingBounds;
          }
          final count = math.min(
            renderedBlocks.length,
            result.blockBounds.length,
          );
          for (var i = 0; i < count; i++) {
            _blockBounds[renderedBlocks[i]] = result.blockBounds[i];
          }
          _boundsSize = renderedSize;
        }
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
          const SingleActivator(LogicalKeyboardKey.keyZ, control: true): _undo,
          const SingleActivator(LogicalKeyboardKey.keyY, control: true): _redo,
          const SingleActivator(
            LogicalKeyboardKey.keyZ,
            control: true,
            shift: true,
          ): _redo,
          if (_eyedropper)
            const SingleActivator(LogicalKeyboardKey.escape): () =>
                _setEyedropper(false),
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
                IconButton(
                  key: const Key('designerUndoButton'),
                  tooltip: 'Undo (Ctrl+Z)',
                  onPressed: _canUndo ? _undo : null,
                  icon: const Icon(Icons.undo),
                ),
                IconButton(
                  key: const Key('designerRedoButton'),
                  tooltip: 'Redo (Ctrl+Y)',
                  onPressed: _canRedo ? _redo : null,
                  icon: const Icon(Icons.redo),
                ),
                IconButton(
                  key: const Key('designerShortcutsButton'),
                  tooltip: 'Keyboard shortcuts',
                  onPressed: _showShortcuts,
                  icon: const Icon(Icons.keyboard_outlined),
                ),
                const SizedBox(width: 8),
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
                _wideLayout = constraints.maxWidth >= 1100;
                final editor = _buildEditorSections(context, problems);
                if (_wideLayout) {
                  final editorWidth = constraints.maxWidth >= 1500
                      ? 540.0
                      : 460.0;
                  return Row(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      SizedBox(
                        width: editorWidth,
                        child: Scrollbar(
                          controller: _editorScroll,
                          child: SingleChildScrollView(
                            key: const Key('designerEditor'),
                            controller: _editorScroll,
                            padding: const EdgeInsets.fromLTRB(16, 16, 16, 48),
                            child: Column(
                              crossAxisAlignment: CrossAxisAlignment.stretch,
                              children: editor,
                            ),
                          ),
                        ),
                      ),
                      const VerticalDivider(width: 1),
                      Expanded(
                        child: _buildWorkspace(context, canvasHeight: null),
                      ),
                    ],
                  );
                }
                // The editor is small, so build it all at once: lazily built
                // lists dispose focused fields that scroll out of view.
                return SingleChildScrollView(
                  key: const Key('designerEditor'),
                  controller: _editorScroll,
                  padding: const EdgeInsets.all(16),
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      _buildWorkspace(
                        context,
                        canvasHeight: math.max(
                          240,
                          constraints.maxHeight * 0.6,
                        ),
                      ),
                      const SizedBox(height: 16),
                      ...editor,
                    ],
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
      Padding(
        padding: const EdgeInsets.fromLTRB(4, 12, 0, 8),
        child: Row(
          children: [
            Expanded(
              child: Semantics(
                header: true,
                child: Text(
                  'Text blocks (${_config.blocks.length})',
                  style: theme.textTheme.titleMedium,
                ),
              ),
            ),
            TextButton(
              key: const Key('designerCollapseBlocks'),
              onPressed: _config.blocks.isEmpty
                  ? null
                  : () => setState(() {
                      final allClosed = _config.blocks.every(
                        _collapsed.contains,
                      );
                      if (allClosed) {
                        _collapsed.removeAll(_config.blocks);
                      } else {
                        _collapsed.addAll(_config.blocks);
                      }
                    }),
              child: Text(
                _config.blocks.isNotEmpty &&
                        _config.blocks.every(_collapsed.contains)
                    ? 'Expand all'
                    : 'Collapse all',
              ),
            ),
          ],
        ),
      ),
      for (var i = 0; i < _config.blocks.length; i++) _buildBlockSection(i),
      Padding(
        padding: const EdgeInsets.symmetric(vertical: 8),
        child: OutlinedButton.icon(
          key: const Key('designerAddBlockButton'),
          onPressed: _config.blocks.length >= 32 ? null : _addBlock,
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
      subtitle: usesImage
          ? 'Image: ${_config.backgroundImage}'
          : 'Solid color ${_config.backgroundColor ?? ''}',
      expanded: _isOpen(_backgroundSection),
      onExpandedChanged: (open) => _setOpen(_backgroundSection, open),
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
            allowAlpha: false,
            value: _config.backgroundColor ?? '#000000',
            onChanged: (value) =>
                _update(() => _config.backgroundColor = value),
          ),
      ],
    );
  }

  Widget _buildFieldsSection() {
    final open = _isOpen(_fieldsSection);
    return _SectionCard(
      title: 'Fields (${_config.fields.length})',
      subtitle: open || _config.fields.isEmpty
          ? 'Values read on each computer at login. Use them in text as '
                '{Name}.'
          : _config.fields.map((field) => '{${field.name}}').join('  '),
      expanded: open,
      onExpandedChanged: (value) => _setOpen(_fieldsSection, value),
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

  /// What the registry key box shows: the admin's own text while it still
  /// matches the field, otherwise the key as Registry Editor writes it.
  String _registryKeyDisplay(OverlayField field) {
    final typed = _registryKeyText[field];
    if (typed != null) {
      final parsed = parseRegistryKeyPath(typed);
      if (parsed.error != null ||
          ((parsed.hive ?? field.hive) == field.hive &&
              parsed.path == field.path)) {
        return typed;
      }
    }
    return formatRegistryKeyPath(field.hive, field.path);
  }

  void _setRegistryKeyText(OverlayField field, String text) {
    _registryKeyText[field] = text;
    final parsed = parseRegistryKeyPath(text);
    if (parsed.error != null) {
      setState(() => _registryKeyErrors[field] = parsed.error);
      return;
    }
    _update(() {
      _registryKeyErrors.remove(field);
      if (parsed.hive != null) field.hive = parsed.hive!;
      field.path = parsed.path;
    });
  }

  Future<void> _browseRegistry(OverlayField field) async {
    final picked = await showRegistryBrowser(
      context,
      executor: _renderer.executor,
      hive: field.hive,
      path: field.path,
      view: field.view,
    );
    if (picked == null || !mounted) return;
    _update(() {
      _registryKeyText.remove(field);
      _registryKeyErrors.remove(field);
      field.hive = picked.hive;
      field.path = picked.path;
      field.view = picked.view;
      if (picked.valueName != null) field.value = picked.valueName!;
    });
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
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: [
                      Expanded(
                        child: _ModelTextField(
                          fieldKey: Key('designerRegistryKey-$index'),
                          label: 'Registry key',
                          helper:
                              r'Paste from Registry Editor, for example '
                              r'HKEY_LOCAL_MACHINE\SOFTWARE\Contoso',
                          errorText: _registryKeyErrors[field],
                          value: _registryKeyDisplay(field),
                          onChanged: (text) => _setRegistryKeyText(field, text),
                        ),
                      ),
                      const SizedBox(width: 8),
                      Padding(
                        padding: const EdgeInsets.only(top: 4),
                        child: OutlinedButton.icon(
                          key: Key('designerRegistryBrowse-$index'),
                          onPressed: () => _browseRegistry(field),
                          icon: const Icon(Icons.account_tree_outlined),
                          label: const Text('Browse…'),
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 12),
                  Wrap(
                    spacing: 12,
                    runSpacing: 12,
                    children: [
                      SizedBox(
                        width: 280,
                        child: _ModelTextField(
                          fieldKey: Key('designerRegistryValue-$index'),
                          label: 'Value name',
                          helper: 'Empty reads the key’s (Default) value',
                          value: field.value,
                          onChanged: (value) =>
                              _update(() => field.value = value),
                        ),
                      ),
                      SizedBox(
                        width: 200,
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
                  if (field.hive == 'HKCU') ...[
                    const SizedBox(height: 8),
                    Text(
                      'HKEY_CURRENT_USER is read for whoever signs in to the '
                      'target PC.',
                      style: Theme.of(context).textTheme.bodySmall,
                    ),
                  ],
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
    final theme = Theme.of(context);
    final block = _config.blocks[index];
    final selected = identical(block, _selectedBlock);
    final custom = block.anchor == wallpaperOverlayCustomAnchor;
    final open = _isOpen(block);
    final firstText = block.lines.isEmpty ? '' : block.lines.first.text.trim();
    final summary =
        '${firstText.isEmpty ? '(empty)' : '“$firstText”'} · '
        '${custom ? 'Custom' : wallpaperOverlayAnchors[block.anchor] ?? block.anchor}'
        ' · ${block.lines.length} line${block.lines.length == 1 ? '' : 's'}';
    final placementHelp = custom
        ? 'Custom: X and Y are a percentage of the screen from its top-left '
              'corner to the top of the block, at its left edge, center or '
              'right edge (following the line alignment). Longer text grows '
              'away from that point.'
        : 'X and Y are a percentage of the screen, measured inward from the '
              'chosen edge. Drag the block in the preview to place it '
              'anywhere.';
    return _SectionCard(
      // A global key lets selecting a block in the preview scroll to it.
      key: GlobalObjectKey(block),
      title: 'Text block ${index + 1}${selected ? ' (selected)' : ''}',
      subtitle: summary,
      highlighted: selected,
      leading: CircleAvatar(
        radius: 14,
        backgroundColor: selected
            ? theme.colorScheme.primary
            : theme.colorScheme.surfaceContainerHighest,
        foregroundColor: selected
            ? theme.colorScheme.onPrimary
            : theme.colorScheme.onSurface,
        child: Text(
          '${index + 1}',
          style: theme.textTheme.labelMedium?.copyWith(color: null),
        ),
      ),
      expanded: open,
      onExpandedChanged: (value) => _setOpen(block, value),
      // Clicking the header selects the block, as picking a layer does.
      onHeaderTap: () {
        if (!open) _setOpen(block, true);
        _selectBlock(block, reveal: false);
      },
      onHover: (hovering) => setState(() {
        if (hovering) {
          _hoveredBlock = block;
        } else if (identical(_hoveredBlock, block)) {
          _hoveredBlock = null;
        }
      }),
      trailing: PopupMenuButton<String>(
        tooltip: 'More actions for text block ${index + 1}',
        icon: const Icon(Icons.more_vert),
        onSelected: (action) {
          switch (action) {
            case 'up':
              _update(() => _swap(_config.blocks, index, index - 1));
            case 'down':
              _update(() => _swap(_config.blocks, index, index + 1));
            case 'duplicate':
              _duplicateBlock(block);
            case 'delete':
              _deleteBlock(block);
          }
        },
        itemBuilder: (context) => [
          PopupMenuItem(
            value: 'duplicate',
            enabled: _config.blocks.length < 32,
            child: const ListTile(
              leading: Icon(Icons.copy_all_outlined),
              title: Text('Duplicate'),
              trailing: Text('Ctrl+D'),
            ),
          ),
          PopupMenuItem(
            value: 'up',
            enabled: index > 0,
            child: const ListTile(
              leading: Icon(Icons.arrow_upward),
              title: Text('Move up'),
            ),
          ),
          PopupMenuItem(
            value: 'down',
            enabled: index < _config.blocks.length - 1,
            child: const ListTile(
              leading: Icon(Icons.arrow_downward),
              title: Text('Move down'),
            ),
          ),
          const PopupMenuDivider(),
          const PopupMenuItem(
            value: 'delete',
            child: ListTile(
              leading: Icon(Icons.delete_outline),
              title: Text('Remove'),
              trailing: Text('Delete'),
            ),
          ),
        ],
      ),
      children: [
        Wrap(
          spacing: 24,
          runSpacing: 16,
          children: [
            _PositionPicker(
              index: index,
              anchor: block.anchor,
              onChanged: (value) => _setAnchor(block, value),
            ),
            SizedBox(
              width: 260,
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  Text('Line alignment', style: theme.textTheme.labelLarge),
                  const SizedBox(height: 6),
                  SegmentedButton<String>(
                    key: Key('blockAlign-$index-${block.align}'),
                    showSelectedIcon: false,
                    segments: const [
                      ButtonSegment(
                        value: 'left',
                        icon: Icon(Icons.format_align_left),
                        tooltip: 'Align lines left',
                      ),
                      ButtonSegment(
                        value: 'center',
                        icon: Icon(Icons.format_align_center),
                        tooltip: 'Center lines',
                      ),
                      ButtonSegment(
                        value: 'right',
                        icon: Icon(Icons.format_align_right),
                        tooltip: 'Align lines right',
                      ),
                    ],
                    selected: {
                      if (wallpaperOverlayAlignments.containsKey(block.align))
                        block.align,
                    },
                    emptySelectionAllowed: true,
                    onSelectionChanged: (selection) {
                      if (selection.isNotEmpty) {
                        _setAlign(block, selection.first);
                      }
                    },
                  ),
                  const SizedBox(height: 16),
                  Row(
                    children: [
                      Expanded(
                        child: _NumberField(
                          label: 'Offset X %',
                          value: block.offsetX,
                          min: -100,
                          max: 100,
                          onChanged: (value) =>
                              _update(() => block.offsetX = value),
                        ),
                      ),
                      const SizedBox(width: 12),
                      Expanded(
                        child: _NumberField(
                          label: 'Offset Y %',
                          value: block.offsetY,
                          min: -100,
                          max: 100,
                          onChanged: (value) =>
                              _update(() => block.offsetY = value),
                        ),
                      ),
                    ],
                  ),
                  const SizedBox(height: 12),
                  _NumberField(
                    label: 'Line spacing',
                    value: block.lineSpacing,
                    min: 0.5,
                    max: 3,
                    onChanged: (value) =>
                        _update(() => block.lineSpacing = value),
                  ),
                ],
              ),
            ),
          ],
        ),
        const SizedBox(height: 8),
        Text(placementHelp, style: theme.textTheme.bodySmall),
        if (!custom)
          Align(
            alignment: AlignmentDirectional.centerStart,
            child: TextButton.icon(
              key: Key('blockResetOffsets-$index'),
              onPressed: block.offsetX == 0 && block.offsetY == 0
                  ? null
                  : () => _update(() {
                      block.offsetX = 0;
                      block.offsetY = 0;
                      _blockBounds.remove(block);
                    }),
              icon: const Icon(Icons.filter_center_focus),
              label: Text(
                'Snap to ${wallpaperOverlayAnchors[block.anchor]?.toLowerCase() ?? 'position'} '
                '(offsets 0)',
              ),
            ),
          ),
        const Divider(height: 24),
        _BlockTextField(
          fieldKey: Key('designerBlockText-$index'),
          blockNumber: index + 1,
          value: block.lines.map((line) => line.text).join('\n'),
          fields: [for (final field in _config.fields) field.name],
          onChanged: (text) => _setBlockText(block, text),
        ),
        const SizedBox(height: 16),
        Text(
          block.lines.length == 1 ? 'Style' : 'Line styles',
          style: theme.textTheme.labelLarge,
        ),
        const SizedBox(height: 8),
        for (var l = 0; l < block.lines.length; l++)
          _buildLineStyle(index, block, l),
        const Divider(height: 24),
        _buildBackdropControls(index, block),
      ],
    );
  }

  /// Settings that keep text readable over busy pictures: a soft blur of the
  /// picture behind the block, and a box of color behind it.
  Widget _buildBackdropControls(int index, OverlayTextBlock block) {
    final theme = Theme.of(context);
    String percent(double value) => '${value.round()}%';
    String blurLabel(double value) => value == 0 ? 'Off' : '${value.round()}';
    final boxColor = block.boxColor;
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Text('Readability', style: theme.textTheme.labelLarge),
        const SizedBox(height: 4),
        Text(
          'Blur or cover a busy background behind this block. Both reach a '
          'little past the text.',
          style: theme.textTheme.bodySmall,
        ),
        const SizedBox(height: 8),
        Row(
          children: [
            const Expanded(child: Text('Blur behind text')),
            Text(blurLabel(block.blur), style: theme.textTheme.bodySmall),
          ],
        ),
        Slider(
          key: Key('blockBlur-$index'),
          value: block.blur.clamp(0, 100).toDouble(),
          max: 100,
          divisions: 20,
          label: blurLabel(block.blur),
          semanticFormatterCallback: blurLabel,
          onChanged: (value) =>
              _update(() => block.blur = value, coalesce: (block, 'blur')),
        ),
        SwitchListTile(
          key: Key('blockBox-$index'),
          contentPadding: EdgeInsets.zero,
          title: const Text('Box behind text'),
          value: boxColor != null,
          onChanged: (on) => _update(() {
            block.boxColor = on ? '#000000' : null;
            if (on && block.boxOpacity == 0) block.boxOpacity = 50;
          }),
        ),
        if (boxColor != null) ...[
          _ColorField(
            label: 'Box color',
            allowAlpha: false,
            value: boxColor,
            onChanged: (value) => _update(() => block.boxColor = value),
          ),
          const SizedBox(height: 8),
          Row(
            children: [
              const Expanded(child: Text('Box opacity')),
              Text(percent(block.boxOpacity), style: theme.textTheme.bodySmall),
            ],
          ),
          Slider(
            key: Key('blockBoxOpacity-$index'),
            value: block.boxOpacity.clamp(0, 100).toDouble(),
            max: 100,
            divisions: 20,
            label: percent(block.boxOpacity),
            semanticFormatterCallback: percent,
            onChanged: (value) => _update(
              () => block.boxOpacity = value,
              coalesce: (block, 'boxOpacity'),
            ),
          ),
        ],
      ],
    );
  }

  /// Sets a block's text, one block line per line of [text]. Existing lines
  /// keep their style; a new line takes the style of the line above it.
  void _setBlockText(OverlayTextBlock block, String text) {
    _update(() {
      final lines = text.split('\n').take(64).toList();
      for (var i = 0; i < lines.length; i++) {
        if (i < block.lines.length) {
          block.lines[i].text = lines[i];
        } else {
          block.lines.add(
            block.lines.isEmpty
                ? OverlayLine(text: lines[i])
                : (block.lines.last.copy()..text = lines[i]),
          );
        }
      }
      if (block.lines.length > lines.length) {
        block.lines.removeRange(lines.length, block.lines.length);
      }
    });
  }

  // Line style rows the admin expanded. A block with one line always shows
  // its style.
  final Set<OverlayLine> _openLineStyles = Set.identity();

  Widget _buildLineStyle(int blockIndex, OverlayTextBlock block, int index) {
    final theme = Theme.of(context);
    final line = block.lines[index];
    final single = block.lines.length == 1;
    final open = single || _openLineStyles.contains(line);
    final label = 'line ${index + 1} of block ${blockIndex + 1}';
    final text = line.text.trim();
    String number(double value) => value == value.roundToDouble()
        ? value.toInt().toString()
        : value.toString();
    final summary = [
      line.font,
      '${number(line.size)}%',
      if (line.bold) 'Bold',
      if (line.italic) 'Italic',
      line.outline == null ? 'No outline' : 'Outline',
    ].join(' · ');

    final header = Semantics(
      button: true,
      expanded: open,
      label: 'Style of $label: “$text”, $summary',
      excludeSemantics: true,
      child: InkWell(
        key: Key('designerLineStyle-$blockIndex-$index'),
        borderRadius: BorderRadius.circular(8),
        onTap: () => setState(() {
          if (!_openLineStyles.remove(line)) _openLineStyles.add(line);
        }),
        child: ConstrainedBox(
          constraints: const BoxConstraints(minHeight: 48),
          child: Padding(
            padding: const EdgeInsets.symmetric(horizontal: 4, vertical: 4),
            child: Row(
              children: [
                Icon(open ? Icons.expand_more : Icons.chevron_right),
                const SizedBox(width: 8),
                _Swatch(
                  color: _parseOverlayColor(line.fill),
                  size: 20,
                  radius: 4,
                ),
                const SizedBox(width: 10),
                Expanded(
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.start,
                    children: [
                      Text(
                        '${index + 1}.  ${text.isEmpty ? '(empty line)' : text}',
                        maxLines: 1,
                        overflow: TextOverflow.ellipsis,
                      ),
                      Text(
                        summary,
                        maxLines: 1,
                        overflow: TextOverflow.ellipsis,
                        style: theme.textTheme.bodySmall,
                      ),
                    ],
                  ),
                ),
              ],
            ),
          ),
        ),
      ),
    );

    final menu = PopupMenuButton<String>(
      tooltip: 'More actions for $label',
      icon: const Icon(Icons.more_vert),
      onSelected: (action) {
        switch (action) {
          case 'up':
            _update(() => _swap(block.lines, index, index - 1));
          case 'down':
            _update(() => _swap(block.lines, index, index + 1));
          case 'all':
            _update(() {
              for (var i = 0; i < block.lines.length; i++) {
                if (i == index) continue;
                block.lines[i] = line.copy()..text = block.lines[i].text;
              }
            });
          case 'delete':
            _update(() => block.lines.removeAt(index));
        }
      },
      itemBuilder: (context) => [
        const PopupMenuItem(
          value: 'all',
          child: ListTile(
            leading: Icon(Icons.format_paint_outlined),
            title: Text('Use this style for every line'),
          ),
        ),
        PopupMenuItem(
          value: 'up',
          enabled: index > 0,
          child: const ListTile(
            leading: Icon(Icons.arrow_upward),
            title: Text('Move line up'),
          ),
        ),
        PopupMenuItem(
          value: 'down',
          enabled: index < block.lines.length - 1,
          child: const ListTile(
            leading: Icon(Icons.arrow_downward),
            title: Text('Move line down'),
          ),
        ),
        const PopupMenuDivider(),
        const PopupMenuItem(
          value: 'delete',
          child: ListTile(
            leading: Icon(Icons.delete_outline),
            title: Text('Remove line'),
          ),
        ),
      ],
    );

    return Padding(
      key: ObjectKey(line),
      padding: const EdgeInsets.only(bottom: 8),
      child: DecoratedBox(
        decoration: BoxDecoration(
          border: Border.all(color: theme.dividerColor),
          borderRadius: BorderRadius.circular(8),
        ),
        child: Padding(
          padding: EdgeInsets.all(single ? 12 : 4),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              if (!single)
                Row(
                  children: [
                    Expanded(child: header),
                    menu,
                  ],
                ),
              if (open) ...[
                if (!single) const SizedBox(height: 8),
                Padding(
                  padding: EdgeInsets.all(single ? 0 : 8),
                  child: _buildLineStyleControls(blockIndex, line, index),
                ),
              ],
            ],
          ),
        ),
      ),
    );
  }

  Widget _buildLineStyleControls(int blockIndex, OverlayLine line, int index) {
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Wrap(
          spacing: 12,
          runSpacing: 12,
          crossAxisAlignment: WrapCrossAlignment.center,
          children: [
            _FontField(
              fieldKey: Key('designerLineFont-$blockIndex-$index'),
              value: line.font,
              onChanged: (value) => _update(() => line.font = value),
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
                  onChanged: (value) => _update(() => line.outline = value),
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
    );
  }

  /// The preview image with a selection box over each text block for
  /// dragging, plus corner handles on the selected block for resizing.
  Widget _buildPreviewCanvas(BuildContext context, Uint8List bytes) {
    return LayoutBuilder(
      builder: (context, constraints) {
        final displayWidth = constraints.maxWidth;
        final displayHeight = constraints.maxHeight;
        final size = _boundsSize;
        final showBoxes =
            size != null && size == _previewSize && displayWidth > 0;
        final scale = showBoxes ? displayWidth / size.$1 : 1.0;
        Rect toDisplay(OverlayBlockBounds b) => Rect.fromLTWH(
          b.left * scale,
          b.top * scale,
          b.width * scale,
          b.height * scale,
        );

        final children = <Widget>[
          Positioned.fill(
            child: GestureDetector(
              onTap: () => setState(() => _selectedBlock = null),
              child: Image.memory(
                bytes,
                key: const Key('designerPreviewImage'),
                fit: BoxFit.fill,
                gaplessPlayback: true,
                semanticLabel:
                    'Wallpaper preview at ${_previewSize.$1} by ${_previewSize.$2}',
              ),
            ),
          ),
          // A stand-in for the taskbar, which covers the bottom of the
          // wallpaper on the target PCs. Bottom positions start above it.
          Positioned(
            left: 0,
            right: 0,
            bottom: 0,
            height: displayHeight * wallpaperOverlayTaskbarFraction,
            child: const IgnorePointer(
              child: ExcludeSemantics(child: _TaskbarMock()),
            ),
          ),
        ];

        if (showBoxes) {
          final drag = _drag;
          final moved = drag?.current;
          if (drag != null && moved != null) {
            // Until the renderer redraws, show the block's pixels at the new
            // place and size.
            final from = toDisplay(drag.start);
            final to = toDisplay(moved);
            final factor = from.width > 0
                ? to.width / from.width
                : (from.height > 0 ? to.height / from.height : 1.0);
            children.add(
              Positioned.fromRect(
                rect: to,
                child: IgnorePointer(
                  child: ClipRect(
                    child: OverflowBox(
                      alignment: Alignment.topLeft,
                      minWidth: 0,
                      minHeight: 0,
                      maxWidth: double.infinity,
                      maxHeight: double.infinity,
                      child: Transform.translate(
                        offset: Offset(-from.left * factor, -from.top * factor),
                        child: SizedBox(
                          width: displayWidth * factor,
                          height: displayHeight * factor,
                          child: Image.memory(
                            bytes,
                            fit: BoxFit.fill,
                            gaplessPlayback: true,
                            excludeFromSemantics: true,
                          ),
                        ),
                      ),
                    ),
                  ),
                ),
              ),
            );
          }
          // Smart guides, in a color that stands out on most wallpapers.
          const guideColor = Color(0xFFFF3D9A);
          final guideX = _guideX;
          if (guideX != null) {
            children.add(
              Positioned(
                left: guideX * scale - 0.5,
                top: 0,
                bottom: 0,
                width: 1,
                child: const IgnorePointer(
                  child: ColoredBox(color: guideColor),
                ),
              ),
            );
          }
          final guideY = _guideY;
          if (guideY != null) {
            children.add(
              Positioned(
                top: guideY * scale - 0.5,
                left: 0,
                right: 0,
                height: 1,
                child: const IgnorePointer(
                  child: ColoredBox(color: guideColor),
                ),
              ),
            );
          }
          final editing = _editingBlock;
          final editingBounds = editing == null ? null : _boundsFor(editing);
          // The selected (or dragged) block's box goes last, on top, so a
          // block it overlaps can never take the press or the drag from it.
          final active = _drag?.block ?? _selectedBlock;
          final order = [
            for (var i = 0; i < _config.blocks.length; i++)
              if (!identical(_config.blocks[i], active)) i,
            for (var i = 0; i < _config.blocks.length; i++)
              if (identical(_config.blocks[i], active)) i,
          ];
          for (final i in order) {
            final block = _config.blocks[i];
            if (identical(block, editing)) continue;
            final bounds = _boundsFor(block);
            if (bounds == null) continue;
            children.add(
              KeyedSubtree(
                key: ObjectKey(block),
                child: _buildBlockBox(
                  context,
                  i,
                  block,
                  toDisplay(bounds),
                  scale,
                ),
              ),
            );
          }
          if (editing != null &&
              editingBounds != null &&
              _config.blocks.any((b) => identical(b, editing))) {
            children.add(
              _buildInlineEditor(
                context,
                editing,
                toDisplay(editingBounds),
                scale,
                size.$2.toDouble(),
              ),
            );
          }
          final selected = _selectedBlock;
          final selectedBounds = selected == null ? null : _boundsFor(selected);
          if (selected != null &&
              !identical(selected, editing) &&
              selectedBounds != null &&
              _config.blocks.any((b) => identical(b, selected))) {
            final rect = toDisplay(selectedBounds);
            for (final corner in const [
              Alignment.topLeft,
              Alignment.topRight,
              Alignment.bottomLeft,
              Alignment.bottomRight,
            ]) {
              children.add(
                _buildResizeHandle(context, selected, rect, corner, scale),
              );
            }
            final drag = _drag;
            if (drag == null) {
              children.add(
                _buildBlockToolbar(
                  context,
                  selected,
                  rect,
                  displayWidth,
                  displayHeight,
                ),
              );
            } else {
              children.add(
                _buildDragReadout(context, drag, rect, displayWidth),
              );
            }
          }
        }

        if (_eyedropper) {
          children.addAll(
            _buildEyedropperLayer(context, Size(displayWidth, displayHeight)),
          );
        }

        return Stack(clipBehavior: Clip.none, children: children);
      },
    );
  }

  /// A small floating toolbar over the selected block, as in slide and
  /// design tools: type, duplicate and remove without leaving the preview.
  Widget _buildBlockToolbar(
    BuildContext context,
    OverlayTextBlock block,
    Rect rect,
    double displayWidth,
    double displayHeight,
  ) {
    final theme = Theme.of(context);
    final index = _indexOf(block);
    const width = 3 * 44.0 + 8;
    const height = 52.0;
    // Above the block if there is room, otherwise below it.
    final above = rect.top - height - 8 >= -24;
    final top = above ? rect.top - height - 8 : rect.bottom + 8;
    final double left = (rect.left + rect.width / 2 - width / 2).clamp(
      0.0,
      math.max(0.0, displayWidth - width),
    );
    Widget button(Key key, String tooltip, IconData icon, VoidCallback onTap) {
      return IconButton(
        key: key,
        tooltip: tooltip,
        onPressed: onTap,
        icon: Icon(icon, size: 20),
        constraints: const BoxConstraints.tightFor(width: 44, height: 44),
      );
    }

    return Positioned(
      left: left,
      top: top.clamp(-24.0, displayHeight - height + 24),
      child: Material(
        elevation: 4,
        color: theme.colorScheme.surfaceContainerHighest,
        borderRadius: BorderRadius.circular(10),
        child: Padding(
          padding: const EdgeInsets.all(4),
          child: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              button(
                const Key('designerBlockEditText'),
                'Type in text block ${index + 1} (Enter)',
                Icons.edit_outlined,
                () => _startEditing(block),
              ),
              button(
                const Key('designerBlockDuplicate'),
                'Duplicate text block ${index + 1} (Ctrl+D)',
                Icons.copy_all_outlined,
                () => _duplicateBlock(block),
              ),
              button(
                const Key('designerBlockDelete'),
                'Remove text block ${index + 1} (Delete)',
                Icons.delete_outline,
                () => _deleteBlock(block),
              ),
            ],
          ),
        ),
      ),
    );
  }

  /// While dragging: where the block is going, or how large it is becoming.
  Widget _buildDragReadout(
    BuildContext context,
    _BlockDrag drag,
    Rect rect,
    double displayWidth,
  ) {
    final theme = Theme.of(context);
    final block = drag.block;
    final String text;
    if (drag.corner == null) {
      text =
          'X ${block.offsetX.toStringAsFixed(1)}%  '
          'Y ${block.offsetY.toStringAsFixed(1)}%';
    } else {
      final first = drag.lines.isEmpty ? 0.0 : drag.lines.first.$1;
      final now = block.lines.isEmpty ? 0.0 : block.lines.first.size;
      text = first > 0
          ? '${(now / first * 100).round()}%'
          : 'Size ${now.toStringAsFixed(2)}%';
    }
    return Positioned(
      left: rect.left.clamp(0.0, math.max(0.0, displayWidth - 140)),
      top: rect.bottom + 8,
      child: IgnorePointer(
        child: DecoratedBox(
          decoration: BoxDecoration(
            color: theme.colorScheme.inverseSurface,
            borderRadius: BorderRadius.circular(6),
          ),
          child: Padding(
            padding: const EdgeInsets.symmetric(horizontal: 8, vertical: 4),
            child: Text(
              text,
              style: theme.textTheme.labelMedium?.copyWith(
                color: theme.colorScheme.onInverseSurface,
                fontFeatures: const [FontFeature.tabularFigures()],
              ),
            ),
          ),
        ),
      ),
    );
  }

  /// A text box over the block, styled like the wallpaper's text, for typing
  /// directly in the preview.
  Widget _buildInlineEditor(
    BuildContext context,
    OverlayTextBlock block,
    Rect rect,
    double scale,
    double screenHeight,
  ) {
    final theme = Theme.of(context);
    final controller = _editController!
      ..pixelsPerPercent = screenHeight / 100 * scale
      ..outlinePixels = screenHeight / 1080 * scale;
    final factor = switch (block.align) {
      'right' => 1.0,
      'center' => 0.5,
      _ => 0.0,
    };
    final textAlign = switch (block.align) {
      'right' => TextAlign.right,
      'center' => TextAlign.center,
      _ => TextAlign.left,
    };
    final index = _config.blocks.indexWhere((b) => identical(b, block));
    return Positioned.fill(
      child: CustomSingleChildLayout(
        delegate: _InlineEditorLayout(
          anchorX: rect.left + rect.width * factor,
          top: rect.top,
          factor: factor,
        ),
        child: DecoratedBox(
          decoration: BoxDecoration(
            border: Border.all(color: theme.colorScheme.primary, width: 2),
          ),
          child: Padding(
            padding: const EdgeInsets.symmetric(horizontal: 4),
            child: IntrinsicWidth(
              child: ConstrainedBox(
                constraints: const BoxConstraints(minWidth: 48),
                child: CallbackShortcuts(
                  bindings: {
                    const SingleActivator(LogicalKeyboardKey.escape):
                        _stopEditing,
                  },
                  child: Semantics(
                    label:
                        'Text of block ${index + 1}. Enter adds a line; '
                        'Escape finishes.',
                    child: TextField(
                      key: const Key('designerInlineEditor'),
                      controller: controller,
                      focusNode: _editFocus,
                      maxLines: null,
                      keyboardType: TextInputType.multiline,
                      textAlign: textAlign,
                      style: controller.styleForLine(0),
                      cursorColor: theme.colorScheme.primary,
                      decoration: const InputDecoration.collapsed(
                        hintText: 'Type text',
                      ),
                      onChanged: _onInlineTextChanged,
                      onTapOutside: (_) => _stopEditing(),
                    ),
                  ),
                ),
              ),
            ),
          ),
        ),
      ),
    );
  }

  Widget _buildBlockBox(
    BuildContext context,
    int index,
    OverlayTextBlock block,
    Rect rect,
    double scale,
  ) {
    final theme = Theme.of(context);
    final selected = identical(block, _selectedBlock);
    final hovered = identical(block, _hoveredBlock);
    // Keep tiny or empty blocks easy to grab.
    final hit = Rect.fromCenter(
      center: rect.center,
      width: math.max(rect.width, 24),
      height: math.max(rect.height, 24),
    );
    final Widget frame;
    if (selected) {
      frame = DecoratedBox(
        decoration: BoxDecoration(
          border: Border.all(color: theme.colorScheme.primary, width: 2),
        ),
        child: DecoratedBox(
          decoration: BoxDecoration(
            border: Border.all(color: Colors.white.withValues(alpha: 0.8)),
          ),
        ),
      );
    } else if (!_showOutlines && !hovered) {
      // Outlines hidden: the preview shows just the wallpaper until the
      // pointer is over a block.
      frame = const SizedBox.expand();
    } else {
      // Black and white lines stay visible on any background.
      final alpha = hovered ? 0.9 : 0.45;
      frame = DecoratedBox(
        decoration: BoxDecoration(
          border: Border.all(color: Colors.black.withValues(alpha: alpha)),
        ),
        child: DecoratedBox(
          decoration: BoxDecoration(
            border: Border.all(color: Colors.white.withValues(alpha: alpha)),
          ),
        ),
      );
    }
    return Positioned.fromRect(
      rect: hit,
      child: Semantics(
        button: true,
        selected: selected,
        label: 'Text block ${index + 1} in the preview',
        hint:
            'Drag to move, or drag a corner to resize. When selected, arrow '
            'keys move it, Shift with an arrow moves farther, and plus or '
            'minus resize it.',
        child: Focus(
          focusNode: _focusNodeFor(block),
          onKeyEvent: (_, event) => _onBlockKey(block, event),
          onFocusChange: (focused) {
            if (focused && !identical(_selectedBlock, block)) {
              _selectBlock(block, focus: false);
            }
          },
          child: MouseRegion(
            cursor: SystemMouseCursors.move,
            onEnter: (_) => setState(() => _hoveredBlock = block),
            onExit: (_) {
              if (identical(_hoveredBlock, block)) {
                setState(() => _hoveredBlock = null);
              }
            },
            // Select on press, so double-click detection does not delay it.
            child: Listener(
              onPointerDown: (_) {
                if (_drag == null) _selectBlock(block);
              },
              child: GestureDetector(
                key: Key('designerPreviewBlock-$index'),
                behavior: HitTestBehavior.opaque,
                // Count movement from the press, so the block stays under the
                // pointer.
                dragStartBehavior: DragStartBehavior.down,
                onDoubleTap: () => _startEditing(block),
                onPanStart: (_) => _startDrag(block),
                onPanUpdate: (details) {
                  if (identical(_drag?.block, block)) {
                    _updateDrag(details.delta, scale);
                  }
                },
                onPanEnd: (_) {
                  if (identical(_drag?.block, block)) _endDrag();
                },
                onPanCancel: () {
                  if (identical(_drag?.block, block)) _endDrag();
                },
                child: Center(
                  child: SizedBox(
                    width: rect.width,
                    height: rect.height,
                    child: frame,
                  ),
                ),
              ),
            ),
          ),
        ),
      ),
    );
  }

  Widget _buildResizeHandle(
    BuildContext context,
    OverlayTextBlock block,
    Rect rect,
    Alignment corner,
    double scale,
  ) {
    final theme = Theme.of(context);
    const hitSize = 24.0;
    final point = corner.withinRect(rect);
    final diagonal = corner.x == corner.y;
    final name = switch (corner) {
      Alignment.topLeft => 'TopLeft',
      Alignment.topRight => 'TopRight',
      Alignment.bottomLeft => 'BottomLeft',
      _ => 'BottomRight',
    };
    return Positioned(
      left: point.dx - hitSize / 2,
      top: point.dy - hitSize / 2,
      width: hitSize,
      height: hitSize,
      // Keyboard users resize with + and -, so the handles stay out of the
      // semantics tree.
      child: ExcludeSemantics(
        child: MouseRegion(
          cursor: diagonal
              ? SystemMouseCursors.resizeUpLeftDownRight
              : SystemMouseCursors.resizeUpRightDownLeft,
          child: GestureDetector(
            key: Key('designerResizeHandle$name'),
            behavior: HitTestBehavior.opaque,
            dragStartBehavior: DragStartBehavior.down,
            onPanStart: (_) => _startDrag(block, corner: corner),
            onPanUpdate: (details) => _updateDrag(details.delta, scale),
            onPanEnd: (_) => _endDrag(),
            onPanCancel: _endDrag,
            child: Center(
              child: Container(
                width: 12,
                height: 12,
                decoration: BoxDecoration(
                  color: Colors.white,
                  border: Border.all(
                    color: theme.colorScheme.primary,
                    width: 2,
                  ),
                ),
              ),
            ),
          ),
        ),
      ),
    );
  }

  void _setEyedropper(bool on) {
    if (on == _eyedropper) return;
    setState(() {
      _eyedropper = on;
      _eyedropperHover = null;
      _eyedropperHoverColor = null;
      if (on) {
        _selectedBlock = null;
        _hoveredBlock = null;
      }
    });
    if (on) unawaited(_previewPixels());
  }

  /// The current preview's pixels, decoded once per render.
  Future<_PreviewPixels?> _previewPixels() {
    final bytes = _previewBytes;
    if (bytes == null) return Future.value();
    if (!identical(bytes, _pixelsSource) || _pixels == null) {
      _pixelsSource = bytes;
      _pixels = _PreviewPixels.decode(bytes);
    }
    return _pixels!;
  }

  /// The color under [position] on a canvas of [canvasSize], or null if the
  /// preview cannot be decoded.
  Future<Color?> _sampleAt(Offset position, Size canvasSize) async {
    if (canvasSize.width <= 0 || canvasSize.height <= 0) return null;
    final pixels = await _previewPixels();
    if (pixels == null) return null;
    return pixels.colorAt(
      position.dx / canvasSize.width,
      position.dy / canvasSize.height,
    );
  }

  Future<void> _hoverEyedropper(Offset position, Size canvasSize) async {
    setState(() => _eyedropperHover = position);
    final color = await _sampleAt(position, canvasSize);
    if (!mounted || !_eyedropper || _eyedropperHover != position) return;
    setState(() => _eyedropperHoverColor = color);
  }

  Future<void> _pickEyedropper(Offset position, Size canvasSize) async {
    final color = await _sampleAt(position, canvasSize);
    if (!mounted || color == null) return;
    setState(() {
      _pickedColor = color;
      _eyedropper = false;
      _eyedropperHover = null;
      _eyedropperHoverColor = null;
    });
  }

  /// A layer over the whole preview that takes clicks while the eyedropper
  /// is on, plus a swatch that follows the pointer.
  List<Widget> _buildEyedropperLayer(BuildContext context, Size canvasSize) {
    final theme = Theme.of(context);
    final hover = _eyedropperHover;
    final hoverColor = _eyedropperHoverColor;
    return [
      Positioned.fill(
        child: Semantics(
          label: 'Eyedropper. Click a point in the preview to read its color.',
          child: MouseRegion(
            cursor: SystemMouseCursors.precise,
            onHover: (event) =>
                unawaited(_hoverEyedropper(event.localPosition, canvasSize)),
            onExit: (_) => setState(() {
              _eyedropperHover = null;
              _eyedropperHoverColor = null;
            }),
            child: GestureDetector(
              key: const Key('designerEyedropperLayer'),
              behavior: HitTestBehavior.opaque,
              onTapUp: (details) =>
                  unawaited(_pickEyedropper(details.localPosition, canvasSize)),
            ),
          ),
        ),
      ),
      if (hover != null && hoverColor != null)
        Positioned(
          // Below and to the right of the pointer, flipped near the edges.
          left: hover.dx + 140 > canvasSize.width
              ? hover.dx - 136
              : hover.dx + 16,
          top: hover.dy + 48 > canvasSize.height
              ? hover.dy - 44
              : hover.dy + 16,
          child: IgnorePointer(
            child: ExcludeSemantics(
              child: Material(
                elevation: 4,
                borderRadius: BorderRadius.circular(6),
                color: theme.colorScheme.surface,
                child: Padding(
                  padding: const EdgeInsets.all(6),
                  child: Row(
                    mainAxisSize: MainAxisSize.min,
                    children: [
                      _ColorSwatchBox(color: hoverColor, size: 20),
                      const SizedBox(width: 6),
                      Text(
                        _hexOf(hoverColor),
                        style: theme.textTheme.bodySmall?.copyWith(
                          fontFamily: 'Consolas',
                        ),
                      ),
                    ],
                  ),
                ),
              ),
            ),
          ),
        ),
    ];
  }

  /// The last color picked with the eyedropper: a swatch, its hex and RGB
  /// values, and a copy button.
  Widget _buildPickedColor(BuildContext context, Color color) {
    final theme = Theme.of(context);
    final hex = _hexOf(color);
    final r = (color.r * 255).round();
    final g = (color.g * 255).round();
    final b = (color.b * 255).round();
    return Semantics(
      liveRegion: true,
      container: true,
      label: 'Picked color $hex, red $r, green $g, blue $b',
      child: Row(
        key: const Key('designerPickedColor'),
        children: [
          ExcludeSemantics(child: _ColorSwatchBox(color: color, size: 28)),
          const SizedBox(width: 12),
          Expanded(
            child: ExcludeSemantics(
              child: SelectableText(
                '$hex   ·   RGB $r, $g, $b',
                key: const Key('designerPickedColorText'),
                style: theme.textTheme.bodyMedium?.copyWith(
                  fontFamily: 'Consolas',
                ),
              ),
            ),
          ),
          TextButton.icon(
            key: const Key('designerCopyPickedColor'),
            onPressed: () {
              unawaited(Clipboard.setData(ClipboardData(text: hex)));
              ScaffoldMessenger.maybeOf(context)?.showSnackBar(
                SnackBar(content: Text('Copied $hex to the clipboard.')),
              );
            },
            icon: const Icon(Icons.content_copy_rounded, size: 18),
            label: const Text('Copy hex'),
          ),
          IconButton(
            tooltip: 'Dismiss picked color',
            onPressed: () => setState(() => _pickedColor = null),
            icon: const Icon(Icons.close),
          ),
        ],
      ),
    );
  }

  static void _swap<T>(List<T> list, int a, int b) {
    final item = list[a];
    list[a] = list[b];
    list[b] = item;
  }

  /// The right side of the designer: a toolbar, the wallpaper on a neutral
  /// pasteboard (scaled to fit, like the canvas in a design tool), and the
  /// renderer's status and messages. With [canvasHeight] null the workspace
  /// fills its parent; otherwise the canvas is at most that tall.
  Widget _buildWorkspace(
    BuildContext context, {
    required double? canvasHeight,
  }) {
    final theme = Theme.of(context);
    final fill = canvasHeight == null;
    final aspect = _previewSize.$1 / _previewSize.$2;

    Widget screen(double width, double height) => SizedBox(
      width: width,
      height: height,
      child: DecoratedBox(
        decoration: BoxDecoration(
          color: theme.colorScheme.surfaceContainerHighest,
          boxShadow: const [
            BoxShadow(
              color: Color(0x40000000),
              blurRadius: 16,
              offset: Offset(0, 4),
            ),
          ],
        ),
        child: _previewBytes == null
            ? Center(
                child: Padding(
                  padding: const EdgeInsets.all(16),
                  child: Text(
                    _rendering
                        ? 'Drawing the preview…'
                        : 'The preview appears here.',
                    textAlign: TextAlign.center,
                  ),
                ),
              )
            : _buildPreviewCanvas(context, _previewBytes!),
      ),
    );

    final pasteboard = ColoredBox(
      key: const Key('designerPasteboard'),
      color: theme.colorScheme.surfaceContainer,
      child: LayoutBuilder(
        builder: (context, constraints) {
          // Leave room around the screen for resize handles and the block
          // toolbar, which can sit just outside it.
          const margin = 32.0;
          final maxWidth = math.max(0.0, constraints.maxWidth - margin * 2);
          final maxHeight = fill
              ? math.max(0.0, constraints.maxHeight - margin * 2)
              : canvasHeight - margin * 2;
          var width = maxWidth;
          var height = width / aspect;
          if (height > maxHeight) {
            height = math.max(0.0, maxHeight);
            width = height * aspect;
          }
          final canvas = Center(child: screen(width, height));
          return fill
              ? canvas
              : SizedBox(height: height + margin * 2, child: canvas);
        },
      ),
    );

    final messages = <Widget>[
      for (final error in _previewErrors)
        _MessageRow(
          icon: Icons.error_outline,
          color: theme.colorScheme.error,
          text: 'Error: $error',
        ),
      for (final warning in _previewWarnings)
        _MessageRow(
          icon: Icons.warning_amber_outlined,
          text: 'Warning: $warning',
        ),
    ];

    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      mainAxisSize: fill ? MainAxisSize.max : MainAxisSize.min,
      children: [
        Padding(
          padding: const EdgeInsets.fromLTRB(16, 12, 16, 8),
          child: _buildToolbar(context),
        ),
        if (_pickedColor case final picked?)
          Padding(
            padding: const EdgeInsets.fromLTRB(16, 0, 16, 8),
            child: _buildPickedColor(context, picked),
          ),
        if (fill) Expanded(child: pasteboard) else pasteboard,
        Padding(
          padding: const EdgeInsets.fromLTRB(16, 8, 16, 12),
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.stretch,
            mainAxisSize: MainAxisSize.min,
            children: [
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
              const SizedBox(height: 4),
              Text(
                'Drawn by the same renderer the target computers use, with '
                'values read on this PC; other monitors show the same image, '
                'filled. Click a text block to select it, drag to move, drag a '
                'corner to resize, and double-click to type.',
                style: theme.textTheme.bodySmall,
              ),
              if (messages.isNotEmpty)
                ConstrainedBox(
                  constraints: const BoxConstraints(maxHeight: 160),
                  child: SingleChildScrollView(
                    child: Column(
                      crossAxisAlignment: CrossAxisAlignment.stretch,
                      children: messages,
                    ),
                  ),
                ),
            ],
          ),
        ),
      ],
    );
  }

  Widget _buildToolbar(BuildContext context) {
    return Wrap(
      spacing: 12,
      runSpacing: 8,
      crossAxisAlignment: WrapCrossAlignment.center,
      children: [
        FilledButton.tonalIcon(
          key: const Key('designerToolbarAddBlock'),
          onPressed: _config.blocks.length >= 32 ? null : _addBlock,
          icon: const Icon(Icons.text_fields),
          label: const Text('Add text'),
        ),
        Semantics(
          label: 'Preview screen shape',
          container: true,
          child: SegmentedButton<(int, int)>(
            key: const Key('designerPreviewSize'),
            showSelectedIcon: false,
            segments: [
              for (final entry in _previewSizes.entries)
                ButtonSegment(
                  value: entry.key,
                  label: Text(entry.value),
                  tooltip: 'Preview a ${entry.value} screen',
                ),
            ],
            selected: {_previewSize},
            onSelectionChanged: (selection) {
              final value = selection.first;
              if (value == _previewSize) return;
              setState(() {
                _previewSize = value;
                // The boxes belong to the old size until the new render.
                _blockBounds.clear();
                _boundsSize = null;
              });
              _schedulePreview(immediate: true);
            },
          ),
        ),
        SizedBox(
          width: 220,
          child: _ModelTextField(
            fieldKey: const Key('designerSampleUserName'),
            label: 'Sample user name',
            hint: 'Empty uses your own',
            dense: true,
            value: _sampleUserName,
            onChanged: (value) {
              setState(() => _sampleUserName = value);
              _schedulePreview();
            },
          ),
        ),
        IconButton(
          key: const Key('designerOutlinesToggle'),
          tooltip: _showOutlines
              ? 'Hide text block outlines'
              : 'Show text block outlines',
          isSelected: _showOutlines,
          onPressed: () => setState(() => _showOutlines = !_showOutlines),
          icon: const Icon(Icons.select_all),
          selectedIcon: const Icon(Icons.highlight_alt),
        ),
        IconButton(
          key: const Key('designerEyedropperToggle'),
          tooltip: _eyedropper
              ? 'Cancel the eyedropper (Esc)'
              : 'Eyedropper: click the preview to read a color',
          isSelected: _eyedropper,
          onPressed: _previewBytes == null
              ? null
              : () => _setEyedropper(!_eyedropper),
          icon: const Icon(Icons.colorize_outlined),
          selectedIcon: const Icon(Icons.colorize),
        ),
        IconButton(
          tooltip: 'Redraw the preview',
          onPressed: _rendering
              ? null
              : () => _schedulePreview(immediate: true),
          icon: const Icon(Icons.refresh),
        ),
      ],
    );
  }

  Future<void> _showShortcuts() {
    const shortcuts = <(String, String)>[
      ('Click a text block', 'Select it and show its settings'),
      ('Drag a text block', 'Move it anywhere (it becomes Custom)'),
      ('Alt while dragging', 'Place freely, without snapping to guides'),
      ('Drag a corner handle', 'Resize every line in the block together'),
      ('Double-click, Enter or F2', 'Type directly on the wallpaper'),
      ('Arrow keys', 'Nudge the selected block 0.1% (Shift: 1%)'),
      ('+ or -', 'Make the selected block larger or smaller'),
      ('Ctrl+D', 'Duplicate the selected block'),
      ('Delete', 'Remove the selected block'),
      ('Esc', 'Finish typing, or clear the selection'),
      ('Ctrl+Z', 'Undo'),
      ('Ctrl+Y or Ctrl+Shift+Z', 'Redo'),
      ('Ctrl+S', 'Save'),
      ('Eyedropper, then click', 'Read a color from the preview'),
    ];
    return showDialog<void>(
      context: context,
      builder: (dialogContext) {
        final theme = Theme.of(dialogContext);
        return AlertDialog(
          title: const Text('Keyboard and mouse shortcuts'),
          content: SizedBox(
            width: 560,
            child: SingleChildScrollView(
              child: Column(
                mainAxisSize: MainAxisSize.min,
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: [
                  for (final (keys, action) in shortcuts)
                    Padding(
                      padding: const EdgeInsets.symmetric(vertical: 6),
                      child: Wrap(
                        spacing: 16,
                        runSpacing: 4,
                        children: [
                          SizedBox(
                            width: 220,
                            child: Text(
                              keys,
                              style: theme.textTheme.bodyMedium?.copyWith(
                                fontWeight: FontWeight.w600,
                              ),
                            ),
                          ),
                          Text(action),
                        ],
                      ),
                    ),
                ],
              ),
            ),
          ),
          actions: [
            FilledButton(
              onPressed: () => Navigator.of(dialogContext).pop(),
              child: const Text('Close'),
            ),
          ],
        );
      },
    );
  }
}

/// [color] as `#RRGGBB`, the form the layout's color fields take.
String _hexOf(Color color) {
  String part(double c) =>
      (c * 255).round().toRadixString(16).padLeft(2, '0').toUpperCase();
  return '#${part(color.r)}${part(color.g)}${part(color.b)}';
}

/// A rendered preview decoded to RGBA pixels, for the eyedropper.
class _PreviewPixels {
  _PreviewPixels(this.width, this.height, this.rgba);

  final int width;
  final int height;
  final ByteData rgba;

  static Future<_PreviewPixels?> decode(Uint8List bytes) async {
    try {
      final codec = await ui.instantiateImageCodec(bytes);
      final frame = await codec.getNextFrame();
      final image = frame.image;
      final data = await image.toByteData(
        format: ui.ImageByteFormat.rawStraightRgba,
      );
      final pixels = data == null
          ? null
          : _PreviewPixels(image.width, image.height, data);
      image.dispose();
      codec.dispose();
      return pixels;
    } catch (_) {
      return null;
    }
  }

  /// The color at fractions [fx], [fy] of the width and height.
  Color colorAt(double fx, double fy) {
    final x = (fx * width).floor().clamp(0, width - 1);
    final y = (fy * height).floor().clamp(0, height - 1);
    final i = (y * width + x) * 4;
    return Color.fromARGB(
      255,
      rgba.getUint8(i),
      rgba.getUint8(i + 1),
      rgba.getUint8(i + 2),
    );
  }
}

/// A square of [color] with a thin border, so light and dark colors both show.
class _ColorSwatchBox extends StatelessWidget {
  const _ColorSwatchBox({required this.color, required this.size});

  final Color color;
  final double size;

  @override
  Widget build(BuildContext context) => Container(
    width: size,
    height: size,
    decoration: BoxDecoration(
      color: color,
      border: Border.all(color: Theme.of(context).colorScheme.outline),
      borderRadius: BorderRadius.circular(4),
    ),
  );
}

/// `#RRGGBB` or `#AARRGGBB` as a [Color], or null if invalid.
Color? _parseOverlayColor(String? value) {
  if (!isWallpaperOverlayColor(value)) return null;
  var digits = value!.substring(1);
  if (digits.length == 6) digits = 'FF$digits';
  return Color(int.parse(digits, radix: 16));
}

/// Edits a whole text block in the preview: one line of text per block line,
/// each drawn in that line's font, size, color and outline, scaled to the
/// preview. New lines copy the style of the last line.
class _BlockTextController extends TextEditingController {
  _BlockTextController(this.block)
    : super(text: block.lines.map((line) => line.text).join('\n'));

  final OverlayTextBlock block;

  /// Preview pixels per 1% of screen height, and per 1080p outline pixel.
  double pixelsPerPercent = 1;
  double outlinePixels = 1;

  TextStyle styleForLine(int index) {
    if (block.lines.isEmpty) return const TextStyle();
    final line = block.lines[math.min(index, block.lines.length - 1)];
    final outline = _parseOverlayColor(line.outline);
    final width = line.outlineWidth * outlinePixels;
    const d = 0.7071;
    return TextStyle(
      fontFamily: line.font,
      fontSize: math.max(line.size * pixelsPerPercent, 1),
      fontWeight: line.bold ? FontWeight.w700 : FontWeight.w400,
      fontStyle: line.italic ? FontStyle.italic : FontStyle.normal,
      color: _parseOverlayColor(line.fill) ?? Colors.white,
      // Flutter's height is a multiple of the font size; the renderer uses
      // the font's own line spacing, which is about 1.3 times that.
      height: block.lineSpacing == 1 ? null : 1.3 * block.lineSpacing,
      // Eight offset copies approximate the renderer's outline.
      shadows: outline == null || width <= 0
          ? null
          : [
              for (final (dx, dy) in const [
                (1.0, 0.0),
                (-1.0, 0.0),
                (0.0, 1.0),
                (0.0, -1.0),
                (d, d),
                (d, -d),
                (-d, d),
                (-d, -d),
              ])
                Shadow(color: outline, offset: Offset(dx * width, dy * width)),
            ],
    );
  }

  @override
  TextSpan buildTextSpan({
    required BuildContext context,
    TextStyle? style,
    required bool withComposing,
  }) {
    if (withComposing && value.isComposingRangeValid) {
      // Keep the IME's composing underline while it is active.
      return super.buildTextSpan(
        context: context,
        style: (style ?? const TextStyle()).merge(styleForLine(0)),
        withComposing: withComposing,
      );
    }
    final lines = text.split('\n');
    return TextSpan(
      style: style,
      children: [
        for (var i = 0; i < lines.length; i++)
          TextSpan(
            text: i < lines.length - 1 ? '${lines[i]}\n' : lines[i],
            style: styleForLine(i),
          ),
      ],
    );
  }
}

/// Places the inline editor at the block's anchor point: its left edge,
/// center or right edge, matching the block's line alignment.
class _InlineEditorLayout extends SingleChildLayoutDelegate {
  _InlineEditorLayout({
    required this.anchorX,
    required this.top,
    required this.factor,
  });

  final double anchorX;
  final double top;
  final double factor;

  @override
  BoxConstraints getConstraintsForChild(BoxConstraints constraints) =>
      constraints.loosen();

  @override
  Offset getPositionForChild(Size size, Size childSize) => Offset(
    (anchorX - childSize.width * factor).clamp(
      0,
      math.max(0, size.width - childSize.width),
    ),
    top.clamp(0, math.max(0, size.height - childSize.height)),
  );

  @override
  bool shouldRelayout(_InlineEditorLayout oldDelegate) =>
      anchorX != oldDelegate.anchorX ||
      top != oldDelegate.top ||
      factor != oldDelegate.factor;
}

/// A drag in progress on the preview: a move (no [corner]) or a resize from
/// [corner]. Positions are in pixels of the rendered preview.
class _BlockDrag {
  _BlockDrag({
    required this.block,
    required this.start,
    required this.lines,
    this.corner,
  });

  final OverlayTextBlock block;
  final OverlayBlockBounds start;
  final Alignment? corner;

  /// Each line's font size and outline width when the drag started.
  final List<(double, double)> lines;
  Offset delta = Offset.zero;
  OverlayBlockBounds? current;

  /// Whether the layout before this drag was saved for Undo.
  bool recorded = false;
}

///////////////////////////////////////////////////////////////////////////////
// Small editing widgets
///////////////////////////////////////////////////////////////////////////////

/// A titled card in the editor. With [expanded] set it can be collapsed to
/// its header, like a panel in a design tool's property inspector.
class _SectionCard extends StatelessWidget {
  const _SectionCard({
    required this.title,
    required this.children,
    this.subtitle,
    this.leading,
    this.trailing,
    this.highlighted = false,
    this.expanded,
    this.onExpandedChanged,
    this.onHeaderTap,
    this.onHover,
    super.key,
  });

  final String title;
  final String? subtitle;
  final Widget? leading;
  final Widget? trailing;
  final List<Widget> children;
  final bool highlighted;
  final bool? expanded;
  final ValueChanged<bool>? onExpandedChanged;
  final VoidCallback? onHeaderTap;
  final ValueChanged<bool>? onHover;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final open = expanded ?? true;
    final heading = Row(
      children: [
        if (leading != null) ...[leading!, const SizedBox(width: 12)],
        Expanded(
          child: Column(
            crossAxisAlignment: CrossAxisAlignment.start,
            children: [
              Semantics(
                header: true,
                child: Text(title, style: theme.textTheme.titleMedium),
              ),
              if (subtitle != null) ...[
                const SizedBox(height: 2),
                Text(
                  subtitle!,
                  style: theme.textTheme.bodySmall?.copyWith(
                    color: theme.colorScheme.onSurfaceVariant,
                  ),
                  maxLines: open ? 3 : 1,
                  overflow: TextOverflow.ellipsis,
                ),
              ],
            ],
          ),
        ),
      ],
    );
    final card = Card(
      margin: const EdgeInsets.only(bottom: 12),
      clipBehavior: Clip.antiAlias,
      color: highlighted ? theme.colorScheme.secondaryContainer : null,
      shape: RoundedRectangleBorder(
        borderRadius: BorderRadius.circular(12),
        side: highlighted
            ? BorderSide(color: theme.colorScheme.primary, width: 2)
            : BorderSide(color: theme.colorScheme.outlineVariant),
      ),
      elevation: highlighted ? 2 : 0,
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(4, 4, 4, 4),
            child: Row(
              children: [
                Expanded(
                  child: InkWell(
                    onTap:
                        onHeaderTap ??
                        (expanded == null
                            ? null
                            : () => onExpandedChanged?.call(!open)),
                    borderRadius: BorderRadius.circular(8),
                    child: ConstrainedBox(
                      constraints: const BoxConstraints(minHeight: 48),
                      child: Padding(
                        padding: const EdgeInsets.fromLTRB(12, 8, 8, 8),
                        child: heading,
                      ),
                    ),
                  ),
                ),
                ?trailing,
                if (expanded != null)
                  IconButton(
                    tooltip: open ? 'Collapse $title' : 'Expand $title',
                    onPressed: () => onExpandedChanged?.call(!open),
                    icon: AnimatedRotation(
                      turns: open ? 0.5 : 0,
                      duration: const Duration(milliseconds: 150),
                      child: const Icon(Icons.expand_more),
                    ),
                  ),
              ],
            ),
          ),
          if (open)
            Padding(
              padding: const EdgeInsets.fromLTRB(16, 4, 16, 16),
              child: Column(
                crossAxisAlignment: CrossAxisAlignment.stretch,
                children: children,
              ),
            ),
        ],
      ),
    );
    if (onHover == null) return card;
    return MouseRegion(
      onEnter: (_) => onHover!(true),
      onExit: (_) => onHover!(false),
      child: card,
    );
  }
}

/// Picks one of the nine positions from a 3 x 3 grid that looks like the
/// screen, or Custom for a block placed by dragging.
class _PositionPicker extends StatelessWidget {
  const _PositionPicker({
    required this.index,
    required this.anchor,
    required this.onChanged,
  });

  final int index;
  final String anchor;
  final ValueChanged<String> onChanged;

  static const _grid = <(String, Alignment)>[
    ('topLeft', Alignment.topLeft),
    ('topCenter', Alignment.topCenter),
    ('topRight', Alignment.topRight),
    ('middleLeft', Alignment.centerLeft),
    ('center', Alignment.center),
    ('middleRight', Alignment.centerRight),
    ('bottomLeft', Alignment.bottomLeft),
    ('bottomCenter', Alignment.bottomCenter),
    ('bottomRight', Alignment.bottomRight),
  ];

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final custom = anchor == wallpaperOverlayCustomAnchor;
    Widget cell(String value, Alignment alignment) {
      final selected = anchor == value;
      final label = wallpaperOverlayAnchors[value]!;
      return Tooltip(
        message: label,
        child: Semantics(
          button: true,
          selected: selected,
          label: 'Position $label',
          excludeSemantics: true,
          child: InkWell(
            key: Key('blockAnchorOption-$index-$value'),
            onTap: () => onChanged(value),
            borderRadius: BorderRadius.circular(6),
            child: Container(
              width: 44,
              height: 44,
              padding: const EdgeInsets.all(8),
              decoration: BoxDecoration(
                color: selected ? theme.colorScheme.primary : null,
                borderRadius: BorderRadius.circular(6),
              ),
              child: Align(
                alignment: alignment,
                child: Container(
                  width: 14,
                  height: 8,
                  decoration: BoxDecoration(
                    color: selected
                        ? theme.colorScheme.onPrimary
                        : theme.colorScheme.onSurfaceVariant,
                    borderRadius: BorderRadius.circular(2),
                  ),
                ),
              ),
            ),
          ),
        ),
      );
    }

    return Column(
      // The key names the current position, which tests and tools read.
      key: Key('blockAnchor-$index-$anchor'),
      crossAxisAlignment: CrossAxisAlignment.start,
      mainAxisSize: MainAxisSize.min,
      children: [
        Text('Position', style: theme.textTheme.labelLarge),
        const SizedBox(height: 6),
        DecoratedBox(
          decoration: BoxDecoration(
            border: Border.all(color: theme.colorScheme.outline),
            borderRadius: BorderRadius.circular(8),
          ),
          child: Padding(
            padding: const EdgeInsets.all(2),
            child: Column(
              mainAxisSize: MainAxisSize.min,
              children: [
                for (var row = 0; row < 3; row++)
                  Row(
                    mainAxisSize: MainAxisSize.min,
                    children: [
                      for (var col = 0; col < 3; col++)
                        cell(_grid[row * 3 + col].$1, _grid[row * 3 + col].$2),
                    ],
                  ),
              ],
            ),
          ),
        ),
        const SizedBox(height: 8),
        ChoiceChip(
          key: Key('blockAnchorOption-$index-custom'),
          avatar: const Icon(Icons.open_with, size: 18),
          label: const Text('Custom'),
          tooltip: custom
              ? 'Placed by dragging. Pick a square above to snap back.'
              : 'Keep the block exactly where it is now, free of any edge',
          selected: custom,
          onSelected: (_) => onChanged(wallpaperOverlayCustomAnchor),
        ),
      ],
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
    this.hint,
    this.errorText,
    this.fieldKey,
    this.keyboardType,
    this.dense = false,
  });

  final String label;
  final String value;
  final ValueChanged<String> onChanged;
  final String? helper;
  final String? hint;
  final String? errorText;
  final Key? fieldKey;
  final TextInputType? keyboardType;
  final bool dense;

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
        hintText: widget.hint,
        helperText: widget.helper,
        helperMaxLines: 2,
        errorText: widget.errorText,
        errorMaxLines: 2,
        isDense: widget.dense,
        border: const OutlineInputBorder(),
      ),
    );
  }
}

/// An error or warning from the renderer, with an icon so its kind does not
/// depend on color.
class _MessageRow extends StatelessWidget {
  const _MessageRow({required this.icon, required this.text, this.color});

  final IconData icon;
  final String text;
  final Color? color;

  @override
  Widget build(BuildContext context) {
    return Padding(
      padding: const EdgeInsets.only(top: 8),
      child: Row(
        crossAxisAlignment: CrossAxisAlignment.start,
        children: [
          Icon(icon, color: color),
          const SizedBox(width: 8),
          Expanded(child: SelectableText(text)),
        ],
      ),
    );
  }
}

/// Picks one of the fonts every Windows PC has, each shown in its own
/// typeface, or any other installed font by name.
class _FontField extends StatefulWidget {
  const _FontField({
    required this.value,
    required this.onChanged,
    this.fieldKey,
  });

  final String value;
  final ValueChanged<String> onChanged;
  final Key? fieldKey;

  @override
  State<_FontField> createState() => _FontFieldState();
}

class _FontFieldState extends State<_FontField> {
  static const _other = '\u0000other';
  late bool _custom = !wallpaperOverlayStandardFonts.contains(widget.value);

  @override
  void didUpdateWidget(covariant _FontField oldWidget) {
    super.didUpdateWidget(oldWidget);
    if (widget.value != oldWidget.value &&
        wallpaperOverlayStandardFonts.contains(widget.value)) {
      _custom = false;
    }
  }

  @override
  Widget build(BuildContext context) {
    final selected = _custom ? _other : widget.value;
    return Wrap(
      spacing: 12,
      runSpacing: 12,
      crossAxisAlignment: WrapCrossAlignment.center,
      children: [
        SizedBox(
          key: widget.fieldKey,
          width: 240,
          child: DropdownButtonFormField<String>(
            // Rebuild when the font changes elsewhere (initialValue is read once).
            key: ValueKey(selected),
            initialValue: selected,
            isExpanded: true,
            decoration: const InputDecoration(
              labelText: 'Font',
              border: OutlineInputBorder(),
            ),
            selectedItemBuilder: (context) => [
              for (final font in wallpaperOverlayStandardFonts)
                Text(font, overflow: TextOverflow.ellipsis),
              const Text('Other font…', overflow: TextOverflow.ellipsis),
            ],
            items: [
              for (final font in wallpaperOverlayStandardFonts)
                DropdownMenuItem(
                  value: font,
                  // Each font previews itself; the name stays readable to
                  // screen readers.
                  child: Semantics(
                    label: font,
                    excludeSemantics: true,
                    child: Text(
                      font,
                      overflow: TextOverflow.ellipsis,
                      style: TextStyle(fontFamily: font),
                    ),
                  ),
                ),
              const DropdownMenuItem(
                value: _other,
                child: Text('Other font…', overflow: TextOverflow.ellipsis),
              ),
            ],
            onChanged: (value) {
              if (value == null) return;
              if (value == _other) {
                setState(() => _custom = true);
              } else {
                setState(() => _custom = false);
                widget.onChanged(value);
              }
            },
          ),
        ),
        if (_custom)
          SizedBox(
            width: 220,
            child: _ModelTextField(
              label: 'Font name',
              helper: 'Must be installed on every target PC',
              value: wallpaperOverlayStandardFonts.contains(widget.value)
                  ? ''
                  : widget.value,
              onChanged: (value) {
                if (value.trim().isNotEmpty) widget.onChanged(value.trim());
              },
            ),
          ),
      ],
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
    this.allowAlpha = true,
  });

  final String label;
  final String value;
  final ValueChanged<String> onChanged;
  final Key? fieldKey;

  /// Whether the picker offers an opacity slider. A background has nothing
  /// behind it, so it is always opaque.
  final bool allowAlpha;

  @override
  State<_ColorField> createState() => _ColorFieldState();
}

class _ColorFieldState extends State<_ColorField> {
  String? _error;

  Future<void> _openPicker() async {
    final picked = await showDialog<String>(
      context: context,
      builder: (_) => _ColorPickerDialog(
        title: widget.label,
        initial: widget.value,
        allowAlpha: widget.allowAlpha,
      ),
    );
    if (!mounted || picked == null) return;
    setState(() => _error = null);
    if (picked != widget.value.toUpperCase()) widget.onChanged(picked);
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final color = _parseOverlayColor(widget.value);
    final name = _presetColors[widget.value.toUpperCase()];
    final description = name ?? widget.value.toUpperCase();
    return Row(
      crossAxisAlignment: CrossAxisAlignment.start,
      children: [
        // The swatch is a mouse shortcut to the picker; keyboard and screen
        // reader users get the same picker from the button at the end.
        ExcludeFocus(
          child: Semantics(
            label: '${widget.label} swatch: $description',
            excludeSemantics: true,
            child: Tooltip(
              message: 'Pick ${widget.label.toLowerCase()}',
              child: InkWell(
                onTap: _openPicker,
                borderRadius: BorderRadius.circular(6),
                child: _Swatch(color: color, size: 48, radius: 6),
              ),
            ),
          ),
        ),
        const SizedBox(width: 12),
        Expanded(
          child: _ModelTextField(
            fieldKey: widget.fieldKey,
            label: widget.label,
            helper:
                name ??
                (widget.allowAlpha ? '#RRGGBB or #AARRGGBB' : '#RRGGBB'),
            value: widget.value,
            errorText: _error,
            onChanged: (text) {
              final trimmed = text.trim();
              final valid =
                  isWallpaperOverlayColor(trimmed) &&
                  (widget.allowAlpha || trimmed.length == 7);
              setState(() => _error = valid ? null : 'Use #RRGGBB');
              if (valid) widget.onChanged(trimmed.toUpperCase());
            },
          ),
        ),
        IconButton(
          tooltip: 'Open the color picker for ${widget.label.toLowerCase()}',
          onPressed: _openPicker,
          icon: Icon(Icons.palette_outlined, color: theme.colorScheme.primary),
        ),
      ],
    );
  }
}

/// A color swatch, drawn over a checkerboard so transparency shows.
class _Swatch extends StatelessWidget {
  const _Swatch({
    required this.color,
    required this.size,
    this.radius = 4,
    this.selected = false,
  });

  final Color? color;
  final double size;
  final double radius;
  final bool selected;

  @override
  Widget build(BuildContext context) {
    final scheme = Theme.of(context).colorScheme;
    return Container(
      width: size,
      height: size,
      decoration: BoxDecoration(
        border: Border.all(
          color: selected ? scheme.primary : scheme.outline,
          width: selected ? 3 : 1,
        ),
        borderRadius: BorderRadius.circular(radius),
      ),
      child: ClipRRect(
        borderRadius: BorderRadius.circular(math.max(0, radius - 1)),
        child: color == null
            ? const Center(child: Icon(Icons.help_outline, size: 20))
            : CustomPaint(
                painter: const _CheckerPainter(),
                child: ColoredBox(color: color!),
              ),
      ),
    );
  }
}

class _CheckerPainter extends CustomPainter {
  const _CheckerPainter();

  @override
  void paint(Canvas canvas, Size size) {
    const cell = 6.0;
    canvas.drawRect(Offset.zero & size, Paint()..color = Colors.white);
    final dark = Paint()..color = const Color(0xFFCCCCCC);
    for (var y = 0; y * cell < size.height; y++) {
      for (var x = y.isEven ? 0 : 1; x * cell < size.width; x += 2) {
        canvas.drawRect(Rect.fromLTWH(x * cell, y * cell, cell, cell), dark);
      }
    }
  }

  @override
  bool shouldRepaint(covariant _CheckerPainter oldDelegate) => false;
}

String _formatOverlayColor(Color color, {required bool allowAlpha}) {
  final argb = color.toARGB32();
  String hex(int value, int digits) =>
      value.toRadixString(16).padLeft(digits, '0').toUpperCase();
  final alpha = (argb >> 24) & 0xFF;
  final rgb = hex(argb & 0xFFFFFF, 6);
  return !allowAlpha || alpha == 0xFF ? '#$rgb' : '#${hex(alpha, 2)}$rgb';
}

/// A color picker: a hue and saturation wheel with brightness and opacity
/// sliders, a hex field and preset swatches. Every control on the wheel also
/// has a slider, so the picker works from the keyboard alone. Returns the
/// chosen color as #RRGGBB or #AARRGGBB, or null when cancelled.
class _ColorPickerDialog extends StatefulWidget {
  const _ColorPickerDialog({
    required this.title,
    required this.initial,
    required this.allowAlpha,
  });

  final String title;
  final String initial;
  final bool allowAlpha;

  @override
  State<_ColorPickerDialog> createState() => _ColorPickerDialogState();
}

class _ColorPickerDialogState extends State<_ColorPickerDialog> {
  late HSVColor _hsv;
  late final Color? _original = _parseOverlayColor(widget.initial);
  late final TextEditingController _hex;
  String? _hexError;

  @override
  void initState() {
    super.initState();
    var start = _hsvOf(_original ?? Colors.white);
    if (!widget.allowAlpha) start = start.withAlpha(1);
    _hsv = start;
    _hex = TextEditingController(text: _value);
  }

  @override
  void dispose() {
    _hex.dispose();
    super.dispose();
  }

  static HSVColor _hsvOf(Color color) => HSVColor.fromColor(color);

  String get _value =>
      _formatOverlayColor(_hsv.toColor(), allowAlpha: widget.allowAlpha);

  /// Applies a change made with the wheel, a slider or a swatch.
  void _set(HSVColor hsv) {
    setState(() {
      _hsv = hsv;
      _hexError = null;
      final text = _value;
      _hex.value = TextEditingValue(
        text: text,
        selection: TextSelection.collapsed(offset: text.length),
      );
    });
  }

  void _setPreset(String value) {
    final color = _parseOverlayColor(value);
    if (color == null) return;
    var hsv = _hsvOf(color);
    // Greys have no hue; keep the current one so the wheel doesn't jump.
    if (hsv.saturation == 0) hsv = hsv.withHue(_hsv.hue);
    _set(hsv.withAlpha(widget.allowAlpha ? _hsv.alpha : 1));
  }

  void _onHexChanged(String text) {
    final trimmed = text.trim().toUpperCase();
    final valid =
        isWallpaperOverlayColor(trimmed) &&
        (widget.allowAlpha || trimmed.length == 7);
    setState(() {
      _hexError = valid
          ? null
          : (widget.allowAlpha ? 'Use #RRGGBB or #AARRGGBB' : 'Use #RRGGBB');
      if (valid) {
        var hsv = _hsvOf(_parseOverlayColor(trimmed)!);
        if (hsv.saturation == 0) hsv = hsv.withHue(_hsv.hue);
        _hsv = hsv;
      }
    });
  }

  void _apply() {
    if (_hexError != null) return;
    Navigator.of(context).pop(_value);
  }

  Widget _slider({
    required String label,
    required String sliderKey,
    required double value,
    required double max,
    required String unit,
    required ValueChanged<double> onChanged,
  }) {
    final theme = Theme.of(context);
    String format(double v) => '${v.round()}$unit';
    return Column(
      crossAxisAlignment: CrossAxisAlignment.stretch,
      children: [
        Row(
          children: [
            Expanded(child: Text(label, style: theme.textTheme.labelLarge)),
            Text(format(value), style: theme.textTheme.bodySmall),
          ],
        ),
        Slider(
          key: Key(sliderKey),
          value: value.clamp(0, max).toDouble(),
          max: max,
          semanticFormatterCallback: format,
          onChanged: onChanged,
        ),
      ],
    );
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final current = _value;
    final controls = SizedBox(
      width: 260,
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.stretch,
        mainAxisSize: MainAxisSize.min,
        children: [
          _slider(
            label: 'Hue',
            sliderKey: 'colorPickerHue',
            value: _hsv.hue,
            max: 360,
            unit: '°',
            onChanged: (v) => _set(_hsv.withHue(v % 360)),
          ),
          _slider(
            label: 'Saturation',
            sliderKey: 'colorPickerSaturation',
            value: _hsv.saturation * 100,
            max: 100,
            unit: '%',
            onChanged: (v) => _set(_hsv.withSaturation(v / 100)),
          ),
          _slider(
            label: 'Brightness',
            sliderKey: 'colorPickerBrightness',
            value: _hsv.value * 100,
            max: 100,
            unit: '%',
            onChanged: (v) => _set(_hsv.withValue(v / 100)),
          ),
          if (widget.allowAlpha)
            _slider(
              label: 'Opacity',
              sliderKey: 'colorPickerOpacity',
              value: _hsv.alpha * 100,
              max: 100,
              unit: '%',
              onChanged: (v) => _set(_hsv.withAlpha(v / 100)),
            ),
          const SizedBox(height: 8),
          TextField(
            key: const Key('colorPickerHex'),
            controller: _hex,
            decoration: InputDecoration(
              labelText: 'Hex',
              border: const OutlineInputBorder(),
              errorText: _hexError,
            ),
            onChanged: _onHexChanged,
            onSubmitted: (_) => _apply(),
          ),
        ],
      ),
    );

    final wheel = Column(
      mainAxisSize: MainAxisSize.min,
      children: [
        _ColorWheel(
          hsv: _hsv,
          size: 220,
          onChanged: (hue, saturation) =>
              _set(_hsv.withHue(hue).withSaturation(saturation)),
        ),
        const SizedBox(height: 16),
        Semantics(
          label:
              'Was ${_presetColors[widget.initial.toUpperCase()] ?? widget.initial.toUpperCase()}, '
              'now ${_presetColors[current] ?? current}',
          excludeSemantics: true,
          child: Row(
            mainAxisSize: MainAxisSize.min,
            children: [
              Column(
                children: [
                  _Swatch(color: _original, size: 44),
                  Text('Before', style: theme.textTheme.bodySmall),
                ],
              ),
              const SizedBox(width: 8),
              const Icon(Icons.arrow_forward, size: 18),
              const SizedBox(width: 8),
              Column(
                children: [
                  _Swatch(color: _hsv.toColor(), size: 44),
                  Text('After', style: theme.textTheme.bodySmall),
                ],
              ),
            ],
          ),
        ),
      ],
    );

    return Dialog(
      child: ConstrainedBox(
        constraints: const BoxConstraints(maxWidth: 600),
        child: Padding(
          padding: const EdgeInsets.fromLTRB(24, 20, 24, 16),
          child: Column(
            mainAxisSize: MainAxisSize.min,
            crossAxisAlignment: CrossAxisAlignment.stretch,
            children: [
              Semantics(
                header: true,
                child: Text(widget.title, style: theme.textTheme.titleLarge),
              ),
              const SizedBox(height: 16),
              Flexible(
                child: SingleChildScrollView(
                  child: Column(
                    crossAxisAlignment: CrossAxisAlignment.stretch,
                    children: [
                      Wrap(
                        spacing: 32,
                        runSpacing: 16,
                        alignment: WrapAlignment.center,
                        children: [wheel, controls],
                      ),
                      const SizedBox(height: 16),
                      Text('Presets', style: theme.textTheme.labelLarge),
                      const SizedBox(height: 8),
                      Wrap(
                        spacing: 4,
                        runSpacing: 4,
                        children: [
                          for (final entry in _presetColors.entries)
                            Semantics(
                              button: true,
                              selected:
                                  current.substring(current.length - 6) ==
                                  entry.key.substring(1),
                              label: '${entry.value} (${entry.key})',
                              excludeSemantics: true,
                              child: Tooltip(
                                message: '${entry.value} (${entry.key})',
                                child: InkWell(
                                  key: Key('colorPickerPreset-${entry.key}'),
                                  onTap: () => _setPreset(entry.key),
                                  borderRadius: BorderRadius.circular(6),
                                  child: Padding(
                                    padding: const EdgeInsets.all(2),
                                    child: _Swatch(
                                      color: _parseOverlayColor(entry.key),
                                      size: 40,
                                      radius: 6,
                                      selected:
                                          current.substring(
                                            current.length - 6,
                                          ) ==
                                          entry.key.substring(1),
                                    ),
                                  ),
                                ),
                              ),
                            ),
                        ],
                      ),
                    ],
                  ),
                ),
              ),
              const SizedBox(height: 16),
              Wrap(
                alignment: WrapAlignment.end,
                spacing: 8,
                runSpacing: 8,
                children: [
                  TextButton(
                    key: const Key('colorPickerCancel'),
                    onPressed: () => Navigator.of(context).pop(),
                    child: const Text('Cancel'),
                  ),
                  FilledButton(
                    key: const Key('colorPickerApply'),
                    onPressed: _hexError == null ? _apply : null,
                    child: const Text('Use this color'),
                  ),
                ],
              ),
            ],
          ),
        ),
      ),
    );
  }
}

/// A hue (angle) and saturation (distance from the center) wheel, shaded by
/// the current brightness. Clicking or dragging picks a point on it.
class _ColorWheel extends StatelessWidget {
  const _ColorWheel({
    required this.hsv,
    required this.size,
    required this.onChanged,
  });

  final HSVColor hsv;
  final double size;
  final void Function(double hue, double saturation) onChanged;

  void _pick(Offset position) {
    final radius = size / 2;
    final offset = position - Offset(radius, radius);
    final saturation = math.min(1.0, offset.distance / radius);
    final hue = offset.distance == 0
        ? hsv.hue
        : (math.atan2(offset.dy, offset.dx) * 180 / math.pi + 360) % 360;
    onChanged(hue, saturation);
  }

  @override
  Widget build(BuildContext context) {
    return Semantics(
      label:
          'Color wheel: hue ${hsv.hue.round()} degrees, saturation '
          '${(hsv.saturation * 100).round()}%. The sliders change the same '
          'values.',
      child: MouseRegion(
        cursor: SystemMouseCursors.precise,
        child: GestureDetector(
          key: const Key('colorPickerWheel'),
          behavior: HitTestBehavior.opaque,
          onPanDown: (details) => _pick(details.localPosition),
          onPanUpdate: (details) => _pick(details.localPosition),
          child: CustomPaint(
            size: Size.square(size),
            painter: _ColorWheelPainter(hsv),
          ),
        ),
      ),
    );
  }
}

class _ColorWheelPainter extends CustomPainter {
  _ColorWheelPainter(this.hsv);

  final HSVColor hsv;

  @override
  void paint(Canvas canvas, Size size) {
    final center = size.center(Offset.zero);
    final radius = math.min(size.width, size.height) / 2;
    final rect = Rect.fromCircle(center: center, radius: radius);
    // Pure hues around the edge, blended to white at the center, then
    // darkened for brightness. This matches HSV exactly, so the color under
    // the pointer is the color picked.
    canvas.drawCircle(
      center,
      radius,
      Paint()
        ..shader = const SweepGradient(
          colors: [
            Color(0xFFFF0000),
            Color(0xFFFFFF00),
            Color(0xFF00FF00),
            Color(0xFF00FFFF),
            Color(0xFF0000FF),
            Color(0xFFFF00FF),
            Color(0xFFFF0000),
          ],
        ).createShader(rect),
    );
    canvas.drawCircle(
      center,
      radius,
      Paint()
        ..shader = const RadialGradient(
          colors: [Color(0xFFFFFFFF), Color(0x00FFFFFF)],
        ).createShader(rect),
    );
    if (hsv.value < 1) {
      canvas.drawCircle(
        center,
        radius,
        Paint()..color = Color.fromRGBO(0, 0, 0, 1 - hsv.value),
      );
    }
    canvas.drawCircle(
      center,
      radius,
      Paint()
        ..style = PaintingStyle.stroke
        ..color = const Color(0x40000000),
    );

    final angle = hsv.hue * math.pi / 180;
    final thumb =
        center +
        Offset(math.cos(angle), math.sin(angle)) * (hsv.saturation * radius);
    canvas.drawCircle(thumb, 11, Paint()..color = hsv.withAlpha(1).toColor());
    canvas.drawCircle(
      thumb,
      11,
      Paint()
        ..style = PaintingStyle.stroke
        ..strokeWidth = 3
        ..color = Colors.white,
    );
    canvas.drawCircle(
      thumb,
      12.5,
      Paint()
        ..style = PaintingStyle.stroke
        ..color = Colors.black54,
    );
  }

  @override
  bool shouldRepaint(covariant _ColorWheelPainter oldDelegate) =>
      oldDelegate.hsv != hsv;
}

/// A block's text, one wallpaper line per line typed, with a menu that
/// inserts a field at the cursor. Stays in step with typing on the preview.
class _BlockTextField extends StatefulWidget {
  const _BlockTextField({
    required this.blockNumber,
    required this.value,
    required this.fields,
    required this.onChanged,
    this.fieldKey,
  });

  final int blockNumber;
  final String value;
  final List<String> fields;
  final ValueChanged<String> onChanged;
  final Key? fieldKey;

  @override
  State<_BlockTextField> createState() => _BlockTextFieldState();
}

class _BlockTextFieldState extends State<_BlockTextField> {
  late final TextEditingController _controller = TextEditingController(
    text: widget.value,
  );

  @override
  void didUpdateWidget(covariant _BlockTextField oldWidget) {
    super.didUpdateWidget(oldWidget);
    if (widget.value != _controller.text) {
      // Changed elsewhere (the preview, undo): keep the cursor if it fits.
      final offset = math.min(
        _controller.selection.isValid
            ? _controller.selection.extentOffset
            : widget.value.length,
        widget.value.length,
      );
      _controller.value = TextEditingValue(
        text: widget.value,
        selection: TextSelection.collapsed(offset: offset),
      );
    }
  }

  @override
  void dispose() {
    _controller.dispose();
    super.dispose();
  }

  void _insert(String token) {
    final text = _controller.text;
    final selection = _controller.selection;
    final start = selection.isValid ? selection.start : text.length;
    final end = selection.isValid ? selection.end : text.length;
    final updated = text.replaceRange(start, end, token);
    _controller.value = TextEditingValue(
      text: updated,
      selection: TextSelection.collapsed(offset: start + token.length),
    );
    widget.onChanged(updated);
  }

  @override
  Widget build(BuildContext context) {
    return TextField(
      key: widget.fieldKey,
      controller: _controller,
      keyboardType: TextInputType.multiline,
      minLines: 2,
      maxLines: null,
      decoration: InputDecoration(
        labelText: 'Text',
        alignLabelWithHint: true,
        helperText:
            'Each line here is a line on the wallpaper. A new line takes the '
            'style of the line above it.',
        helperMaxLines: 3,
        border: const OutlineInputBorder(),
        suffixIcon: PopupMenuButton<String>(
          tooltip: 'Insert a field into text block ${widget.blockNumber}',
          icon: const Icon(Icons.data_object),
          enabled: widget.fields.isNotEmpty,
          onSelected: (name) => _insert('{$name}'),
          itemBuilder: (context) => [
            for (final name in widget.fields)
              PopupMenuItem(value: name, child: Text('{$name}')),
          ],
        ),
      ),
      onChanged: widget.onChanged,
    );
  }
}

/// A simple, translucent taskbar drawn over the preview, so it's clear what
/// part of the wallpaper the real taskbar covers.
class _TaskbarMock extends StatelessWidget {
  const _TaskbarMock();

  @override
  Widget build(BuildContext context) {
    return LayoutBuilder(
      key: const Key('designerTaskbar'),
      builder: (context, constraints) {
        final height = constraints.maxHeight;
        final icon = height * 0.5;
        return DecoratedBox(
          decoration: const BoxDecoration(
            color: Color(0xCC1C1C1C),
            border: Border(top: BorderSide(color: Color(0x33FFFFFF))),
          ),
          child: Row(
            mainAxisAlignment: MainAxisAlignment.center,
            children: [
              for (var i = 0; i < 6; i++)
                Container(
                  width: icon,
                  height: icon,
                  margin: EdgeInsets.symmetric(horizontal: icon * 0.25),
                  decoration: BoxDecoration(
                    color: i == 0
                        ? const Color(0x9960A5FA)
                        : const Color(0x55FFFFFF),
                    borderRadius: BorderRadius.circular(icon * 0.2),
                  ),
                ),
            ],
          ),
        );
      },
    );
  }
}
