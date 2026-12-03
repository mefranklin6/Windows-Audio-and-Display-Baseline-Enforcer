// A Registry Editor–style browser for picking a registry value for a
// Wallpaper Overlay field. It reads this PC's registry with `reg.exe query`,
// which never changes anything.

import 'package:material_ui/material_ui.dart';

import 'native_orchestrator.dart';
import 'wallpaper_overlay.dart';

class RegistryBrowserResult {
  const RegistryBrowserResult({
    required this.hive,
    required this.path,
    required this.view,
    this.valueName,
  });

  final String hive;
  final String path;
  final int view;

  /// The chosen value ('' for the default value), or null to keep the
  /// field's current value name.
  final String? valueName;
}

Future<RegistryBrowserResult?> showRegistryBrowser(
  BuildContext context, {
  required CommandExecutor executor,
  String hive = 'HKLM',
  String path = '',
  int view = 64,
}) {
  return showDialog<RegistryBrowserResult>(
    context: context,
    builder: (_) => RegistryBrowserDialog(
      executor: executor,
      initialHive: hive,
      initialPath: path,
      initialView: view,
    ),
  );
}

class RegistryBrowserDialog extends StatefulWidget {
  const RegistryBrowserDialog({
    required this.executor,
    this.initialHive = 'HKLM',
    this.initialPath = '',
    this.initialView = 64,
    super.key,
  });

  final CommandExecutor executor;
  final String initialHive;
  final String initialPath;
  final int initialView;

  @override
  State<RegistryBrowserDialog> createState() => _RegistryBrowserDialogState();
}

class _RegistryBrowserDialogState extends State<RegistryBrowserDialog> {
  final _address = TextEditingController();
  final _filter = TextEditingController();

  /// Null at the top level ("Computer"), which lists the two hives.
  String? _hive;
  String _path = '';
  late int _view = widget.initialView == 32 ? 32 : 64;
  RegistryKeyListing _listing = const RegistryKeyListing();
  bool _loading = true;
  String? _addressError;
  String? _selectedValue;
  int _request = 0;

  @override
  void initState() {
    super.initState();
    _hive = widget.initialHive == 'HKCU' ? 'HKCU' : 'HKLM';
    _path = widget.initialPath;
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (mounted) {
        _navigate(_hive, widget.initialPath, fallBackToParent: true);
      }
    });
  }

  @override
  void dispose() {
    _address.dispose();
    _filter.dispose();
    super.dispose();
  }

  String get _location =>
      _hive == null ? 'Computer' : formatRegistryKeyPath(_hive!, _path);

  Future<void> _navigate(
    String? hive,
    String path, {
    bool fallBackToParent = false,
  }) async {
    final request = ++_request;
    setState(() {
      _hive = hive;
      _path = path;
      _address.text = _hive == null
          ? 'Computer'
          : 'Computer\\${formatRegistryKeyPath(hive!, path)}';
      _addressError = null;
      _selectedValue = null;
      _filter.clear();
      _loading = hive != null;
      _listing = hive == null
          ? const RegistryKeyListing(
              subkeys: ['HKEY_LOCAL_MACHINE', 'HKEY_CURRENT_USER'],
            )
          : const RegistryKeyListing();
    });
    if (hive == null) return;
    final listing = await queryRegistryKey(
      widget.executor,
      hive: hive,
      path: path,
      view: _view,
    );
    if (!mounted || request != _request) return;
    if (listing.error != null && fallBackToParent && path.isNotEmpty) {
      // The field's key does not exist on this PC; open the nearest parent.
      final parent = path.contains(r'\')
          ? path.substring(0, path.lastIndexOf(r'\'))
          : '';
      await _navigate(hive, parent, fallBackToParent: true);
      return;
    }
    setState(() {
      _listing = listing;
      _loading = false;
    });
  }

  void _openSubkey(String name) {
    if (_hive == null) {
      _navigate(name == 'HKEY_CURRENT_USER' ? 'HKCU' : 'HKLM', '');
    } else {
      _navigate(_hive, _path.isEmpty ? name : '$_path\\$name');
    }
  }

  void _up() {
    if (_hive == null) return;
    if (_path.isEmpty) {
      _navigate(null, '');
    } else {
      final cut = _path.lastIndexOf(r'\');
      _navigate(_hive, cut < 0 ? '' : _path.substring(0, cut));
    }
  }

  void _goToAddress(String text) {
    final trimmed = text.trim();
    if (trimmed.isEmpty || trimmed.toLowerCase() == 'computer') {
      _navigate(null, '');
      return;
    }
    final parsed = parseRegistryKeyPath(trimmed);
    if (parsed.error != null) {
      setState(() => _addressError = parsed.error);
      return;
    }
    _navigate(parsed.hive ?? _hive ?? 'HKLM', parsed.path);
  }

  void _use({required bool withValue}) {
    final hive = _hive;
    if (hive == null) return;
    Navigator.of(context).pop(
      RegistryBrowserResult(
        hive: hive,
        path: _path,
        view: _view,
        valueName: withValue ? _selectedValue : null,
      ),
    );
  }

  bool _matches(String text) {
    final filter = _filter.text.trim().toLowerCase();
    return filter.isEmpty || text.toLowerCase().contains(filter);
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final size = MediaQuery.sizeOf(context);
    final subkeys = _listing.subkeys.where(_matches).toList();
    final values = _listing.values
        .where((value) => _matches(value.displayName))
        .toList();
    final keysPane = _Pane(
      title: 'Keys',
      empty: _loading ? 'Reading…' : 'No subkeys',
      children: [
        for (final name in subkeys)
          ListTile(
            key: Key('registrySubkey-$name'),
            dense: true,
            leading: const Icon(Icons.folder_outlined),
            title: Text(name, overflow: TextOverflow.ellipsis),
            onTap: () => _openSubkey(name),
          ),
      ],
    );
    final valuesPane = _Pane(
      title: 'Values',
      empty: _hive == null
          ? 'Open a hive to see its values'
          : (_loading ? 'Reading…' : 'No values'),
      children: [
        for (final value in values)
          ListTile(
            key: Key('registryValue-${value.displayName}'),
            dense: true,
            selected: _selectedValue == value.name,
            leading: Icon(
              value.type.contains('SZ') ? Icons.text_fields : Icons.numbers,
            ),
            title: Text(value.displayName, overflow: TextOverflow.ellipsis),
            subtitle: Text(
              '${value.type}  ${value.data}',
              maxLines: 1,
              overflow: TextOverflow.ellipsis,
            ),
            onTap: () => setState(() => _selectedValue = value.name),
          ),
      ],
    );
    final wide = size.width >= 760;
    return AlertDialog(
      title: const Text('Choose a registry value'),
      content: SizedBox(
        width: size.width >= 1000 ? 900 : size.width - 80,
        height: size.height >= 760 ? 560 : size.height - 200,
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                IconButton(
                  key: const Key('registryUpButton'),
                  tooltip: 'Up one level',
                  onPressed: _hive == null ? null : _up,
                  icon: const Icon(Icons.arrow_upward),
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: TextField(
                    key: const Key('registryAddress'),
                    controller: _address,
                    decoration: InputDecoration(
                      labelText: 'Address',
                      helperText:
                          'Type or paste a key and press Enter, as in '
                          'Registry Editor',
                      errorText: _addressError,
                      border: const OutlineInputBorder(),
                    ),
                    onSubmitted: _goToAddress,
                  ),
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
                  width: 260,
                  child: TextField(
                    controller: _filter,
                    decoration: const InputDecoration(
                      labelText: 'Filter',
                      prefixIcon: Icon(Icons.filter_list),
                      border: OutlineInputBorder(),
                      isDense: true,
                    ),
                    onChanged: (_) => setState(() {}),
                  ),
                ),
                SegmentedButton<int>(
                  segments: const [
                    ButtonSegment(value: 64, label: Text('64-bit view')),
                    ButtonSegment(value: 32, label: Text('32-bit view')),
                  ],
                  selected: {_view},
                  onSelectionChanged: (selection) {
                    setState(() => _view = selection.first);
                    _navigate(_hive, _path);
                  },
                ),
              ],
            ),
            const SizedBox(height: 12),
            Semantics(
              liveRegion: true,
              child: Text(
                _listing.error != null
                    ? 'Could not read $_location: ${_listing.error}'
                    : _location,
                key: const Key('registryLocation'),
                style: _listing.error != null
                    ? TextStyle(color: theme.colorScheme.error)
                    : theme.textTheme.titleSmall,
              ),
            ),
            const SizedBox(height: 8),
            Expanded(
              child: wide
                  ? Row(
                      crossAxisAlignment: CrossAxisAlignment.stretch,
                      children: [
                        Expanded(flex: 2, child: keysPane),
                        const SizedBox(width: 12),
                        Expanded(flex: 3, child: valuesPane),
                      ],
                    )
                  : Column(
                      crossAxisAlignment: CrossAxisAlignment.stretch,
                      children: [
                        Expanded(child: keysPane),
                        const SizedBox(height: 12),
                        Expanded(child: valuesPane),
                      ],
                    ),
            ),
            const SizedBox(height: 8),
            Text(
              'This shows the registry of this PC. Targets are read when '
              'users sign in; HKEY_CURRENT_USER there is the signed-in user, '
              'not you.',
              style: theme.textTheme.bodySmall,
            ),
          ],
        ),
      ),
      actions: [
        TextButton(
          onPressed: () => Navigator.of(context).pop(),
          child: const Text('Cancel'),
        ),
        OutlinedButton(
          key: const Key('registryUseKeyButton'),
          onPressed: _hive == null || _path.isEmpty
              ? null
              : () => _use(withValue: false),
          child: const Text('Use key only'),
        ),
        FilledButton(
          key: const Key('registryUseValueButton'),
          onPressed: _hive == null || _path.isEmpty || _selectedValue == null
              ? null
              : () => _use(withValue: true),
          child: const Text('Use selected value'),
        ),
      ],
    );
  }
}

class _Pane extends StatelessWidget {
  const _Pane({
    required this.title,
    required this.empty,
    required this.children,
  });

  final String title;
  final String empty;
  final List<Widget> children;

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    return DecoratedBox(
      decoration: BoxDecoration(
        border: Border.all(color: theme.dividerColor),
        borderRadius: BorderRadius.circular(8),
      ),
      child: Column(
        crossAxisAlignment: CrossAxisAlignment.stretch,
        children: [
          Padding(
            padding: const EdgeInsets.fromLTRB(12, 8, 12, 4),
            child: Semantics(
              header: true,
              child: Text(title, style: theme.textTheme.titleSmall),
            ),
          ),
          const Divider(height: 1),
          Expanded(
            child: children.isEmpty
                ? Center(child: Text(empty))
                : ListView(children: children),
          ),
        ],
      ),
    );
  }
}
