// Live target sources: an Active Directory OU (queried with ADSI by
// utility_scripts/QueryActiveDirectory.ps1) and, in beta, the device members of
// a Microsoft Entra ID group (utility_scripts/QueryEntraId.ps1). Both scripts
// are read-only and print one JSON object on their last stdout line.

import 'dart:convert';
import 'dart:io';

import 'native_orchestrator.dart';

abstract final class DirectoryTimeouts {
  static const Duration activeDirectory = Duration(seconds: 90);

  /// Long enough for an interactive Microsoft sign-in on first use.
  static const Duration entraId = Duration(minutes: 5);
}

final _hostnameCharacters = RegExp(r'^[A-Za-z0-9_.-]+$');

class ActiveDirectoryTargetQuery {
  const ActiveDirectoryTargetQuery({
    this.searchBase = '',
    this.includeSubOus = true,
    this.skipDisabled = true,
    this.nameFilter = '',
  });

  factory ActiveDirectoryTargetQuery.fromJson(Object? json) {
    if (json is! Map) return const ActiveDirectoryTargetQuery();
    return ActiveDirectoryTargetQuery(
      searchBase: json['search_base'] is String
          ? json['search_base'] as String
          : '',
      includeSubOus: json['include_sub_ous'] is bool
          ? json['include_sub_ous'] as bool
          : true,
      skipDisabled: json['skip_disabled'] is bool
          ? json['skip_disabled'] as bool
          : true,
      nameFilter: json['name_filter'] is String
          ? json['name_filter'] as String
          : '',
    );
  }

  /// Distinguished name of the OU or container to search.
  final String searchBase;
  final bool includeSubOus;
  final bool skipDisabled;

  /// Optional LDAP wildcard on the computer name, such as `RM101-*`.
  final String nameFilter;

  ActiveDirectoryTargetQuery copyWith({
    String? searchBase,
    bool? includeSubOus,
    bool? skipDisabled,
    String? nameFilter,
  }) {
    return ActiveDirectoryTargetQuery(
      searchBase: searchBase ?? this.searchBase,
      includeSubOus: includeSubOus ?? this.includeSubOus,
      skipDisabled: skipDisabled ?? this.skipDisabled,
      nameFilter: nameFilter ?? this.nameFilter,
    );
  }

  Map<String, Object> toJson() => {
    'search_base': searchBase,
    'include_sub_ous': includeSubOus,
    'skip_disabled': skipDisabled,
    'name_filter': nameFilter,
  };

  /// A short description for logs and status lines.
  String describe() {
    final parts = <String>[
      searchBase,
      if (!includeSubOus) 'this OU only',
      if (nameFilter.trim().isNotEmpty) 'name ${nameFilter.trim()}',
    ];
    return parts.join(', ');
  }
}

class EntraTargetGroup {
  const EntraTargetGroup({
    required this.id,
    required this.name,
    this.description = '',
  });

  static EntraTargetGroup? fromJson(Object? json) {
    if (json is! Map) return null;
    final id = json['id'];
    final name = json['name'];
    if (id is! String || id.trim().isEmpty) return null;
    return EntraTargetGroup(
      id: id.trim(),
      name: name is String && name.trim().isNotEmpty ? name.trim() : id.trim(),
      description: json['description'] is String
          ? json['description'] as String
          : '',
    );
  }

  final String id;
  final String name;
  final String description;

  Map<String, Object> toJson() => {'id': id, 'name': name};
}

class DirectoryContainer {
  const DirectoryContainer({
    required this.dn,
    required this.name,
    required this.isOu,
  });

  final String dn;
  final String name;

  /// False for built-in containers such as `CN=Computers`.
  final bool isOu;
}

class DirectoryListing {
  const DirectoryListing({
    this.domain = '',
    this.base = '',
    this.children = const [],
    this.error,
  });

  final String domain;
  final String base;
  final List<DirectoryContainer> children;
  final String? error;

  bool get ok => error == null;
}

class EntraGroupListing {
  const EntraGroupListing({this.groups = const [], this.error, this.code});

  final List<EntraTargetGroup> groups;
  final String? error;
  final String? code;

  bool get ok => error == null;
}

class DirectoryQueryResult {
  const DirectoryQueryResult({
    this.targets = const [],
    this.skippedDisabled = 0,
    this.invalidNames = const [],
    this.error,
    this.code,
  });

  /// Valid hostnames, without duplicates (ignoring case).
  final List<String> targets;
  final int skippedDisabled;

  /// Names that could not be used as hostnames and were left out.
  final List<String> invalidNames;
  final String? error;

  /// A machine-readable reason, such as `module_missing`.
  final String? code;

  bool get ok => error == null;

  String summary() {
    final count = targets.length;
    final parts = <String>['$count ${count == 1 ? 'PC' : 'PCs'}'];
    if (skippedDisabled > 0) parts.add('$skippedDisabled disabled skipped');
    if (invalidNames.isNotEmpty) {
      parts.add('${invalidNames.length} with unusable names skipped');
    }
    return parts.join(', ');
  }
}

/// Parent DN of [dn], or null at the domain root (only DC= components left).
String? parentDistinguishedName(String dn) {
  final trimmed = dn.trim();
  if (trimmed.isEmpty || trimmed.toUpperCase().startsWith('DC=')) return null;
  for (var index = 0; index < trimmed.length; index++) {
    final character = trimmed[index];
    if (character == r'\') {
      index++;
      continue;
    }
    if (character == ',') {
      final parent = trimmed.substring(index + 1).trim();
      return parent.isEmpty ? null : parent;
    }
  }
  return null;
}

/// Same rules as the targets file: letters, digits, `_`, `.`, `-`, up to 253.
bool isUsableHostname(String name) =>
    name.length <= 253 && _hostnameCharacters.hasMatch(name);

DirectoryQueryResult _targetsFromNames(Iterable<Object?> names, int skipped) {
  final targets = <String>[];
  final invalid = <String>[];
  final seen = <String>{};
  for (final raw in names) {
    if (raw is! String) continue;
    final name = raw.trim();
    if (name.isEmpty) continue;
    if (!isUsableHostname(name)) {
      invalid.add(name);
      continue;
    }
    if (seen.add(name.toLowerCase())) targets.add(name);
  }
  return DirectoryQueryResult(
    targets: targets,
    skippedDisabled: skipped,
    invalidNames: invalid,
  );
}

class _ScriptOutcome {
  const _ScriptOutcome({this.json, this.error, this.code});

  final Map<String, dynamic>? json;
  final String? error;
  final String? code;
}

abstract class _DirectoryScriptClient {
  _DirectoryScriptClient({
    required this.executor,
    required this.projectRoot,
    required this.scriptName,
    required this.timeout,
  });

  final CommandExecutor executor;
  final String projectRoot;
  final String scriptName;
  final Duration timeout;

  String get scriptPath =>
      '$projectRoot${Platform.pathSeparator}utility_scripts'
      '${Platform.pathSeparator}$scriptName';

  Future<_ScriptOutcome> _run(List<String> scriptArguments) async {
    CommandResult result;
    try {
      result = await executor.run(
        'powershell.exe',
        <String>[
          '-NoLogo',
          '-NoProfile',
          '-NonInteractive',
          '-ExecutionPolicy',
          'Bypass',
          '-File',
          scriptPath,
          ...scriptArguments,
        ],
        workingDirectory: projectRoot,
        timeout: timeout,
      );
    } on ProcessException catch (error) {
      return _ScriptOutcome(error: 'PowerShell could not start: $error');
    }

    final lines = const LineSplitter()
        .convert(result.stdout)
        .map((line) => line.trim())
        .where((line) => line.isNotEmpty)
        .toList();
    Map<String, dynamic>? json;
    if (lines.isNotEmpty) {
      try {
        final decoded = jsonDecode(lines.last);
        if (decoded is Map<String, dynamic>) json = decoded;
      } on FormatException {
        json = null;
      }
    }
    if (json == null) {
      final detail = result.stderr.trim().isNotEmpty
          ? result.stderr.trim()
          : lines.isNotEmpty
          ? lines.last
          : 'exit code ${result.exitCode}';
      return _ScriptOutcome(error: '$scriptName returned no result: $detail');
    }
    if (json['ok'] != true) {
      final message = json['error'];
      return _ScriptOutcome(
        json: json,
        error: message is String && message.trim().isNotEmpty
            ? message.trim()
            : '$scriptName failed (exit code ${result.exitCode}).',
        code: json['code'] is String ? json['code'] as String : null,
      );
    }
    return _ScriptOutcome(json: json);
  }
}

class ActiveDirectoryClient extends _DirectoryScriptClient {
  ActiveDirectoryClient({required super.executor, required super.projectRoot})
    : super(
        scriptName: 'QueryActiveDirectory.ps1',
        timeout: DirectoryTimeouts.activeDirectory,
      );

  /// Lists OUs and containers directly under [base], or under the domain root
  /// when [base] is empty.
  Future<DirectoryListing> listOus([String base = '']) async {
    final outcome = await _run([
      '-Mode',
      'ListOus',
      if (base.trim().isNotEmpty) ...['-SearchBase', base.trim()],
    ]);
    if (outcome.error != null) return DirectoryListing(error: outcome.error);
    final json = outcome.json!;
    final children = <DirectoryContainer>[];
    final rawChildren = json['children'];
    if (rawChildren is List) {
      for (final child in rawChildren) {
        if (child is! Map) continue;
        final dn = child['dn'];
        if (dn is! String || dn.isEmpty) continue;
        final name = child['name'];
        children.add(
          DirectoryContainer(
            dn: dn,
            name: name is String && name.isNotEmpty ? name : dn,
            isOu: child['kind'] == 'ou',
          ),
        );
      }
    }
    return DirectoryListing(
      domain: json['domain'] is String ? json['domain'] as String : '',
      base: json['base'] is String ? json['base'] as String : base,
      children: children,
    );
  }

  Future<DirectoryQueryResult> queryComputers(
    ActiveDirectoryTargetQuery query,
  ) async {
    if (query.searchBase.trim().isEmpty) {
      return const DirectoryQueryResult(error: 'Choose an OU first.');
    }
    final outcome = await _run([
      '-Mode',
      'Computers',
      '-SearchBase',
      query.searchBase.trim(),
      if (query.includeSubOus) '-Recurse',
      if (!query.skipDisabled) '-IncludeDisabled',
      if (query.nameFilter.trim().isNotEmpty) ...[
        '-NameFilter',
        query.nameFilter.trim(),
      ],
    ]);
    if (outcome.error != null) {
      return DirectoryQueryResult(error: outcome.error, code: outcome.code);
    }
    return _resultFromJson(outcome.json!);
  }
}

class EntraIdClient extends _DirectoryScriptClient {
  EntraIdClient({required super.executor, required super.projectRoot})
    : super(scriptName: 'QueryEntraId.ps1', timeout: DirectoryTimeouts.entraId);

  Future<EntraGroupListing> searchGroups(String text) async {
    final outcome = await _run([
      '-Mode',
      'ListGroups',
      if (text.trim().isNotEmpty) ...['-Search', text.trim()],
    ]);
    if (outcome.error != null) {
      return EntraGroupListing(error: outcome.error, code: outcome.code);
    }
    final groups = <EntraTargetGroup>[];
    final raw = outcome.json!['groups'];
    if (raw is List) {
      for (final item in raw) {
        final group = EntraTargetGroup.fromJson(item);
        if (group != null) groups.add(group);
      }
    }
    return EntraGroupListing(groups: groups);
  }

  Future<DirectoryQueryResult> queryDevices(
    EntraTargetGroup group, {
    bool skipDisabled = true,
  }) async {
    final outcome = await _run([
      '-Mode',
      'Devices',
      '-GroupId',
      group.id,
      if (!skipDisabled) '-IncludeDisabled',
    ]);
    if (outcome.error != null) {
      return DirectoryQueryResult(error: outcome.error, code: outcome.code);
    }
    return _resultFromJson(outcome.json!);
  }
}

DirectoryQueryResult _resultFromJson(Map<String, dynamic> json) {
  final computers = json['computers'];
  final skipped = json['disabledSkipped'];
  return _targetsFromNames(
    computers is List ? computers : const [],
    skipped is int ? skipped : 0,
  );
}
