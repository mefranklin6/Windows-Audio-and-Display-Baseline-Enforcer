import 'package:deployment_orchestrator_app/update_checker.dart';
import 'package:flutter_test/flutter_test.dart';

void main() {
  test('requests an explicit relaunch from the silent update installer', () {
    expect(updateInstallerArguments, contains('/SILENT'));
    expect(updateInstallerArguments, contains('/RELAUNCHAPP=1'));
    expect(updateInstallerArguments, isNot(contains('/RESTARTAPPLICATIONS')));
  });

  test('compares release versions with optional v prefix and build number', () {
    expect(compareVersions('v1.2.0', '1.1.9'), greaterThan(0));
    expect(compareVersions('1.2.0', 'v1.2'), 0);
    expect(compareVersions('v2.0.0+4', '1.99.99'), greaterThan(0));
    expect(compareVersions('1.0.0', '1.0.1'), lessThan(0));
  });

  test('reports whether a newer release is available', () {
    const update = UpdateCheckResult(
      currentVersion: '1.0.0',
      latestVersion: 'v1.1.0',
      releaseUrl: releasesPageUrl,
      downloadUrl: null,
    );
    expect(update.updateAvailable, isTrue);
    expect(update.preferredUrl, releasesPageUrl);
    expect(update.canInstall, isFalse);
  });

  test('selects an installer and its matching checksum asset', () {
    final update = parseRelease({
      'tag_name': 'v1.2.0',
      'html_url': 'https://example.test/release',
      'assets': [
        {
          'name': 'Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator-1.2.0-Setup.exe.sha256',
          'browser_download_url': 'https://example.test/setup.sha256',
        },
        {
          'name': 'Windows-Audio-and-Display-Baseline-Enforcer-Orchestrator-1.2.0-Setup.exe',
          'browser_download_url': 'https://example.test/setup.exe',
        },
      ],
    });

    expect(update.downloadUrl, 'https://example.test/setup.exe');
    expect(update.checksumUrl, 'https://example.test/setup.sha256');
    expect(update.canInstall, isTrue);
  });

  test('reads the release notes and a distinct release name', () {
    final withNotes = parseRelease({
      'tag_name': 'v1.2.0',
      'name': 'Spring cleanup',
      'body': '\n- Faster monitoring\n',
    });
    expect(withNotes.releaseNotes, '- Faster monitoring');
    expect(withNotes.releaseName, 'Spring cleanup');

    final plain = parseRelease({'tag_name': 'v1.2.0', 'name': 'v1.2.0'});
    expect(plain.releaseNotes, isEmpty);
    expect(plain.releaseName, isNull);
  });

  test('formats release notes without a Markdown renderer', () {
    final lines = formatReleaseNotes(
      '3 December 2026\n'
      '\n'
      '#### New Features\n'
      '\n'
      '- **Re-monitor** selected PCs\n'
      '  - Keeps the current `filter`\n'
      '* See [the docs](https://example.test) for details\n',
    );

    expect(lines, const [
      ReleaseNoteLine(ReleaseNoteKind.text, '3 December 2026'),
      ReleaseNoteLine(ReleaseNoteKind.heading, 'New Features'),
      ReleaseNoteLine(ReleaseNoteKind.bullet, 'Re-monitor selected PCs'),
      ReleaseNoteLine(
        ReleaseNoteKind.bullet,
        'Keeps the current filter',
        level: 1,
      ),
      ReleaseNoteLine(ReleaseNoteKind.bullet, 'See the docs for details'),
    ]);
    expect(formatReleaseNotes('  \n'), isEmpty);
  });

  test(
    'rejects an installer asset name that could escape the update folder',
    () {
      expect(
        () => parseRelease({
          'tag_name': 'v1.2.0',
          'assets': [
            {
              'name': r'..\app-1.2.0-Setup.exe',
              'browser_download_url': 'https://example.test/setup.exe',
            },
          ],
        }),
        throwsFormatException,
      );
    },
  );

  test('parses only the checksum for the expected installer', () {
    const expected =
        '0123456789abcdef0123456789abcdef0123456789abcdef0123456789abcdef';
    expect(
      parseSha256Checksum(
        '$expected  app-1.2.0-Setup.exe\n'
        'ffffffffffffffffffffffffffffffffffffffffffffffffffffffffffffffff  another.exe\n',
        expectedFileName: 'app-1.2.0-Setup.exe',
      ),
      expected,
    );
    expect(
      () => parseSha256Checksum(
        '$expected  another.exe',
        expectedFileName: 'app-1.2.0-Setup.exe',
      ),
      throwsFormatException,
    );
  });
}
