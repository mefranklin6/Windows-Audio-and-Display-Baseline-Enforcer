import 'dart:convert';
import 'dart:io';

import 'package:flutter_test/flutter_test.dart';

import 'package:deployment_orchestrator_app/native_orchestrator.dart';
import 'package:deployment_orchestrator_app/target_directory.dart';

class RecordingExecutor implements CommandExecutor {
  RecordingExecutor(this.handler);

  final CommandResult Function(List<String> arguments) handler;
  final List<List<String>> calls = [];
  final List<Duration?> timeouts = [];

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
    timeouts.add(timeout);
    return handler(arguments);
  }
}

CommandResult jsonResult(Object json, {int exitCode = 0}) =>
    CommandResult(exitCode: exitCode, stdout: 'noise\n${jsonEncode(json)}\n');

const root = r'C:\app';

void main() {
  group('ActiveDirectoryClient', () {
    test('builds the computers query and cleans the names', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': true,
          'computers': ['RM101-01', 'rm101-01', 'RM101-02', 'BAD NAME', ''],
          'disabledSkipped': 3,
        }),
      );
      final client = ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      );

      final result = await client.queryComputers(
        const ActiveDirectoryTargetQuery(
          searchBase: 'OU=Rooms,DC=example,DC=edu',
          nameFilter: ' RM101-* ',
        ),
      );

      expect(result.ok, isTrue);
      expect(result.targets, ['RM101-01', 'RM101-02']);
      expect(result.invalidNames, ['BAD NAME']);
      expect(result.skippedDisabled, 3);
      expect(result.summary(), contains('3 disabled skipped'));
      final call = executor.calls.single;
      expect(call.first, 'powershell.exe');
      expect(call, containsAllInOrder(['-ExecutionPolicy', 'Bypass', '-File']));
      expect(
        call,
        contains(
          '$root${Platform.pathSeparator}utility_scripts'
          '${Platform.pathSeparator}QueryActiveDirectory.ps1',
        ),
      );
      expect(
        call,
        containsAllInOrder([
          '-Mode',
          'Computers',
          '-SearchBase',
          'OU=Rooms,DC=example,DC=edu',
          '-Recurse',
          '-NameFilter',
          'RM101-*',
        ]),
      );
      expect(call, isNot(contains('-IncludeDisabled')));
      expect(executor.timeouts.single, DirectoryTimeouts.activeDirectory);
    });

    test('passes the one-level and include-disabled options', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({'ok': true, 'computers': <String>[]}),
      );
      await ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      ).queryComputers(
        const ActiveDirectoryTargetQuery(
          searchBase: 'OU=Rooms,DC=example,DC=edu',
          includeSubOus: false,
          skipDisabled: false,
        ),
      );
      final call = executor.calls.single;
      expect(call, isNot(contains('-Recurse')));
      expect(call, contains('-IncludeDisabled'));
      expect(call, isNot(contains('-NameFilter')));
    });

    test('does not run without an OU', () async {
      final executor = RecordingExecutor((_) => jsonResult({'ok': true}));
      final result = await ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      ).queryComputers(const ActiveDirectoryTargetQuery());
      expect(result.ok, isFalse);
      expect(executor.calls, isEmpty);
    });

    test('reports the script error', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': false,
          'error': 'Could not open the OU.',
        }, exitCode: 1),
      );
      final result = await ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      ).queryComputers(const ActiveDirectoryTargetQuery(searchBase: 'DC=x'));
      expect(result.ok, isFalse);
      expect(result.error, 'Could not open the OU.');
    });

    test('reports output that is not JSON', () async {
      final executor = RecordingExecutor(
        (_) => const CommandResult(
          exitCode: 1,
          stdout: 'something odd',
          stderr: 'File not found',
        ),
      );
      final result = await ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      ).queryComputers(const ActiveDirectoryTargetQuery(searchBase: 'DC=x'));
      expect(result.ok, isFalse);
      expect(result.error, contains('File not found'));
    });

    test('lists OUs at the domain root and below a base', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': true,
          'domain': 'example.edu',
          'base': 'DC=example,DC=edu',
          'children': [
            {'dn': 'OU=Rooms,DC=example,DC=edu', 'name': 'Rooms', 'kind': 'ou'},
            {
              'dn': 'CN=Computers,DC=example,DC=edu',
              'name': 'Computers',
              'kind': 'container',
            },
            {'name': 'missing dn'},
          ],
        }),
      );
      final client = ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      );

      final listing = await client.listOus();
      expect(listing.ok, isTrue);
      expect(listing.domain, 'example.edu');
      expect(listing.children.map((child) => child.name), [
        'Rooms',
        'Computers',
      ]);
      expect(listing.children.first.isOu, isTrue);
      expect(listing.children.last.isOu, isFalse);
      expect(executor.calls.single, isNot(contains('-SearchBase')));

      await client.listOus('OU=Rooms,DC=example,DC=edu');
      expect(
        executor.calls.last,
        containsAllInOrder(['-SearchBase', 'OU=Rooms,DC=example,DC=edu']),
      );
    });

    test('maps a failure to start PowerShell to an error', () async {
      final executor = RecordingExecutor(
        (_) => throw const ProcessException('powershell.exe', []),
      );
      final listing = await ActiveDirectoryClient(
        executor: executor,
        projectRoot: root,
      ).listOus();
      expect(listing.ok, isFalse);
      expect(listing.error, contains('PowerShell could not start'));
    });
  });

  group('EntraIdClient', () {
    test('queries device members of the group', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': true,
          'computers': ['KIOSK-1', 'KIOSK-2'],
          'disabledSkipped': 0,
        }),
      );
      final result = await EntraIdClient(executor: executor, projectRoot: root)
          .queryDevices(
            const EntraTargetGroup(
              id: '00000000-0000-0000-0000-000000000001',
              name: 'Kiosks',
            ),
          );
      expect(result.targets, ['KIOSK-1', 'KIOSK-2']);
      expect(
        executor.calls.single,
        containsAllInOrder([
          '-Mode',
          'Devices',
          '-GroupId',
          '00000000-0000-0000-0000-000000000001',
        ]),
      );
      expect(executor.calls.single.join(' '), contains('QueryEntraId.ps1'));
      expect(executor.timeouts.single, DirectoryTimeouts.entraId);
    });

    test('reports a missing Graph module', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': false,
          'code': 'module_missing',
          'error': 'Install-Module Microsoft.Graph.Authentication',
        }, exitCode: 1),
      );
      final listing = await EntraIdClient(
        executor: executor,
        projectRoot: root,
      ).searchGroups('Lab');
      expect(listing.ok, isFalse);
      expect(listing.code, 'module_missing');
      expect(listing.error, contains('Microsoft.Graph.Authentication'));
      expect(
        executor.calls.single,
        containsAllInOrder(['-Mode', 'ListGroups', '-Search', 'Lab']),
      );
    });

    test('parses group search results', () async {
      final executor = RecordingExecutor(
        (_) => jsonResult({
          'ok': true,
          'groups': [
            {'id': 'abc', 'name': 'Lab PCs', 'description': 'All labs'},
            {'name': 'no id'},
          ],
        }),
      );
      final listing = await EntraIdClient(
        executor: executor,
        projectRoot: root,
      ).searchGroups('');
      expect(listing.groups.single.name, 'Lab PCs');
      expect(listing.groups.single.description, 'All labs');
      expect(executor.calls.single, isNot(contains('-Search')));
    });
  });

  group('settings', () {
    test('AD query round-trips and tolerates bad values', () {
      const query = ActiveDirectoryTargetQuery(
        searchBase: 'OU=Rooms,DC=example,DC=edu',
        includeSubOus: false,
        skipDisabled: false,
        nameFilter: 'RM*',
      );
      final restored = ActiveDirectoryTargetQuery.fromJson(
        jsonDecode(jsonEncode(query.toJson())),
      );
      expect(restored.searchBase, query.searchBase);
      expect(restored.includeSubOus, isFalse);
      expect(restored.skipDisabled, isFalse);
      expect(restored.nameFilter, 'RM*');

      final fallback = ActiveDirectoryTargetQuery.fromJson({
        'search_base': 5,
        'include_sub_ous': 'yes',
      });
      expect(fallback.searchBase, '');
      expect(fallback.includeSubOus, isTrue);
      expect(fallback.skipDisabled, isTrue);
      expect(ActiveDirectoryTargetQuery.fromJson(null).searchBase, '');
    });

    test('Entra group round-trips and rejects a missing id', () {
      final group = EntraTargetGroup.fromJson(
        const EntraTargetGroup(id: 'abc', name: 'Labs').toJson(),
      );
      expect(group?.id, 'abc');
      expect(group?.name, 'Labs');
      expect(EntraTargetGroup.fromJson({'name': 'Labs'}), isNull);
      expect(EntraTargetGroup.fromJson('abc'), isNull);
    });
  });

  test('parentDistinguishedName walks up and stops at the domain', () {
    expect(
      parentDistinguishedName('OU=A,OU=B,DC=example,DC=edu'),
      'OU=B,DC=example,DC=edu',
    );
    expect(
      parentDistinguishedName(r'OU=A\, B,DC=example,DC=edu'),
      'DC=example,DC=edu',
    );
    expect(parentDistinguishedName('DC=example,DC=edu'), isNull);
    expect(parentDistinguishedName(''), isNull);
  });
}
