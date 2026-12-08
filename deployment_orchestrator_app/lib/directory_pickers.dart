// Dialogs for choosing a live target source: an Active Directory OU browser
// and a (beta) Microsoft Entra ID group picker. Both only read the directory.

import 'package:material_ui/material_ui.dart';

import 'target_directory.dart';

Future<String?> showOuBrowser(
  BuildContext context, {
  required ActiveDirectoryClient client,
  String initialDn = '',
}) {
  return showDialog<String>(
    context: context,
    builder: (_) => OuBrowserDialog(client: client, initialDn: initialDn),
  );
}

class OuBrowserDialog extends StatefulWidget {
  const OuBrowserDialog({required this.client, this.initialDn = '', super.key});

  final ActiveDirectoryClient client;
  final String initialDn;

  @override
  State<OuBrowserDialog> createState() => _OuBrowserDialogState();
}

class _OuBrowserDialogState extends State<OuBrowserDialog> {
  final _address = TextEditingController();
  final _filter = TextEditingController();

  DirectoryListing _listing = const DirectoryListing();
  String _base = '';
  bool _loading = true;
  int _request = 0;

  @override
  void initState() {
    super.initState();
    WidgetsBinding.instance.addPostFrameCallback((_) {
      if (mounted) _navigate(widget.initialDn, fallBackToRoot: true);
    });
  }

  @override
  void dispose() {
    _address.dispose();
    _filter.dispose();
    super.dispose();
  }

  Future<void> _navigate(String dn, {bool fallBackToRoot = false}) async {
    final request = ++_request;
    setState(() {
      _loading = true;
      _filter.clear();
      _address.text = dn;
    });
    final listing = await widget.client.listOus(dn);
    if (!mounted || request != _request) return;
    if (!listing.ok && fallBackToRoot && dn.trim().isNotEmpty) {
      await _navigate('');
      return;
    }
    setState(() {
      _listing = listing;
      _loading = false;
      if (listing.ok) {
        _base = listing.base;
        _address.text = listing.base;
      }
    });
  }

  void _up() {
    final parent = parentDistinguishedName(_base);
    if (parent != null) _navigate(parent);
  }

  bool _matches(DirectoryContainer child) {
    final filter = _filter.text.trim().toLowerCase();
    return filter.isEmpty || child.name.toLowerCase().contains(filter);
  }

  String get _status {
    if (_loading) return 'Reading Active Directory…';
    if (!_listing.ok) {
      return 'Could not read Active Directory: ${_listing.error}';
    }
    final count = _listing.children.length;
    return '$_base — $count ${count == 1 ? 'item' : 'items'}';
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final size = MediaQuery.sizeOf(context);
    final children = _listing.children.where(_matches).toList();
    final canUse = !_loading && _listing.ok && _base.isNotEmpty;
    return AlertDialog(
      title: Semantics(
        header: true,
        child: const Text('Choose an Active Directory OU'),
      ),
      content: SizedBox(
        width: size.width >= 860 ? 760 : size.width - 80,
        height: size.height >= 760 ? 540 : size.height - 200,
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                IconButton(
                  key: const Key('ouUpButton'),
                  tooltip: 'Up one level',
                  onPressed: _loading || parentDistinguishedName(_base) == null
                      ? null
                      : _up,
                  icon: const Icon(Icons.arrow_upward),
                ),
                const SizedBox(width: 8),
                Expanded(
                  child: TextField(
                    key: const Key('ouAddress'),
                    controller: _address,
                    decoration: const InputDecoration(
                      labelText: 'Distinguished name',
                      helperText:
                          'Type or paste an OU, such as '
                          'OU=Classrooms,DC=example,DC=edu, and press Enter',
                      border: OutlineInputBorder(),
                    ),
                    onSubmitted: (text) => _navigate(text.trim()),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            TextField(
              key: const Key('ouFilter'),
              controller: _filter,
              decoration: const InputDecoration(
                labelText: 'Filter',
                prefixIcon: Icon(Icons.filter_list),
                border: OutlineInputBorder(),
                isDense: true,
              ),
              onChanged: (_) => setState(() {}),
            ),
            const SizedBox(height: 12),
            Semantics(
              container: true,
              liveRegion: true,
              label: _status,
              child: ExcludeSemantics(
                child: Text(
                  _status,
                  key: const Key('ouStatus'),
                  style: _listing.ok || _loading
                      ? theme.textTheme.titleSmall
                      : TextStyle(color: theme.colorScheme.error),
                ),
              ),
            ),
            const SizedBox(height: 8),
            Expanded(
              child: DecoratedBox(
                decoration: BoxDecoration(
                  border: Border.all(color: theme.dividerColor),
                  borderRadius: BorderRadius.circular(8),
                ),
                child: children.isEmpty
                    ? Center(
                        child: Text(
                          _loading ? 'Reading…' : 'No OUs or containers here',
                        ),
                      )
                    : ListView(
                        children: [
                          for (final child in children)
                            ListTile(
                              key: Key('ouChild-${child.dn}'),
                              leading: Icon(
                                child.isOu
                                    ? Icons.folder_outlined
                                    : Icons.inventory_2_outlined,
                              ),
                              title: Text(
                                child.name,
                                overflow: TextOverflow.ellipsis,
                              ),
                              subtitle: Text(
                                child.isOu
                                    ? 'Organizational unit'
                                    : 'Container',
                              ),
                              trailing: const Icon(Icons.chevron_right),
                              onTap: () => _navigate(child.dn),
                            ),
                        ],
                      ),
              ),
            ),
            const SizedBox(height: 8),
            Text(
              'Open an OU, then choose “Use this OU”. Reading uses your '
              'Windows sign-in and changes nothing in Active Directory.',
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
        FilledButton(
          key: const Key('ouUseButton'),
          onPressed: canUse ? () => Navigator.of(context).pop(_base) : null,
          child: const Text('Use this OU'),
        ),
      ],
    );
  }
}

Future<EntraTargetGroup?> showEntraGroupPicker(
  BuildContext context, {
  required EntraIdClient client,
}) {
  return showDialog<EntraTargetGroup>(
    context: context,
    builder: (_) => EntraGroupPickerDialog(client: client),
  );
}

class EntraGroupPickerDialog extends StatefulWidget {
  const EntraGroupPickerDialog({required this.client, super.key});

  final EntraIdClient client;

  @override
  State<EntraGroupPickerDialog> createState() => _EntraGroupPickerDialogState();
}

class _EntraGroupPickerDialogState extends State<EntraGroupPickerDialog> {
  final _search = TextEditingController();

  EntraGroupListing? _listing;
  EntraTargetGroup? _selected;
  bool _loading = false;
  int _request = 0;

  @override
  void dispose() {
    _search.dispose();
    super.dispose();
  }

  Future<void> _runSearch() async {
    final request = ++_request;
    setState(() {
      _loading = true;
      _selected = null;
    });
    final listing = await widget.client.searchGroups(_search.text);
    if (!mounted || request != _request) return;
    setState(() {
      _listing = listing;
      _loading = false;
    });
  }

  String get _status {
    if (_loading) {
      return 'Searching Entra ID… A Microsoft sign-in window may open.';
    }
    final listing = _listing;
    if (listing == null) {
      return 'Search for a group by the start of its name.';
    }
    if (!listing.ok) return 'Could not search Entra ID: ${listing.error}';
    final count = listing.groups.length;
    return '$count ${count == 1 ? 'group' : 'groups'} found';
  }

  @override
  Widget build(BuildContext context) {
    final theme = Theme.of(context);
    final size = MediaQuery.sizeOf(context);
    final listing = _listing;
    final failed = listing != null && !listing.ok;
    final groups = listing?.groups ?? const <EntraTargetGroup>[];
    return AlertDialog(
      title: Semantics(
        header: true,
        child: const Text('Choose an Entra ID group (Beta)'),
      ),
      content: SizedBox(
        width: size.width >= 760 ? 660 : size.width - 80,
        height: size.height >= 700 ? 480 : size.height - 200,
        child: Column(
          crossAxisAlignment: CrossAxisAlignment.stretch,
          children: [
            Row(
              crossAxisAlignment: CrossAxisAlignment.start,
              children: [
                Expanded(
                  child: TextField(
                    key: const Key('entraGroupSearch'),
                    controller: _search,
                    enabled: !_loading,
                    decoration: const InputDecoration(
                      labelText: 'Group name starts with',
                      border: OutlineInputBorder(),
                    ),
                    onSubmitted: (_) => _runSearch(),
                  ),
                ),
                const SizedBox(width: 8),
                SizedBox(
                  height: 56,
                  child: OutlinedButton.icon(
                    key: const Key('entraGroupSearchButton'),
                    onPressed: _loading ? null : _runSearch,
                    icon: const Icon(Icons.search),
                    label: const Text('Search'),
                  ),
                ),
              ],
            ),
            const SizedBox(height: 12),
            Semantics(
              container: true,
              liveRegion: true,
              label: _status,
              child: ExcludeSemantics(
                child: Text(
                  _status,
                  key: const Key('entraGroupStatus'),
                  style: failed
                      ? TextStyle(color: theme.colorScheme.error)
                      : theme.textTheme.titleSmall,
                ),
              ),
            ),
            const SizedBox(height: 8),
            Expanded(
              child: DecoratedBox(
                decoration: BoxDecoration(
                  border: Border.all(color: theme.dividerColor),
                  borderRadius: BorderRadius.circular(8),
                ),
                child: groups.isEmpty
                    ? Center(
                        child: Text(
                          _loading ? 'Searching…' : 'No groups to show',
                        ),
                      )
                    : ListView(
                        children: [
                          for (final group in groups)
                            ListTile(
                              key: Key('entraGroup-${group.id}'),
                              selected: _selected?.id == group.id,
                              leading: Icon(
                                _selected?.id == group.id
                                    ? Icons.radio_button_checked
                                    : Icons.radio_button_unchecked,
                              ),
                              title: Text(
                                group.name,
                                overflow: TextOverflow.ellipsis,
                              ),
                              subtitle: Text(
                                group.description.isEmpty
                                    ? group.id
                                    : group.description,
                                maxLines: 1,
                                overflow: TextOverflow.ellipsis,
                              ),
                              onTap: () => setState(() => _selected = group),
                            ),
                        ],
                      ),
              ),
            ),
            const SizedBox(height: 8),
            Text(
              'Uses the Microsoft.Graph.Authentication PowerShell module with '
              'read-only permissions. Device members of the group, including '
              'nested groups, become targets.',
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
        FilledButton(
          key: const Key('entraGroupUseButton'),
          onPressed: _selected == null
              ? null
              : () => Navigator.of(context).pop(_selected),
          child: const Text('Use this group'),
        ),
      ],
    );
  }
}
