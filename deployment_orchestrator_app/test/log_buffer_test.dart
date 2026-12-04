import 'package:deployment_orchestrator_app/log_buffer.dart';
import 'package:flutter_test/flutter_test.dart';

void main() {
  test('keeps lines in order and splits multi-line messages', () {
    final buffer = LogBuffer();
    buffer.add('first');
    buffer.add('second\nthird');
    buffer.addAll(['fourth', 'fifth\nsixth']);

    expect(buffer.lines, [
      'first',
      'second',
      'third',
      'fourth',
      'fifth',
      'sixth',
    ]);
    expect(buffer.join(), 'first\nsecond\nthird\nfourth\nfifth\nsixth');
  });

  test('drops the oldest lines past the cap and counts them', () {
    final buffer = LogBuffer(maxLines: 10);
    for (var i = 0; i < 25; i++) {
      buffer.add('line $i');
    }

    expect(buffer.length, 10);
    expect(buffer.trimmedLineCount, 15);
    expect(buffer.lines.first, 'line 15');
    expect(buffer.lines.last, 'line 24');
  });

  test('replaceAll and clear reset the trimmed count', () {
    final buffer = LogBuffer(maxLines: 3);
    buffer.addAll(['a', 'b', 'c', 'd']);
    expect(buffer.trimmedLineCount, 1);

    buffer.replaceAll(['x', 'y']);
    expect(buffer.lines, ['x', 'y']);
    expect(buffer.trimmedLineCount, 0);

    buffer.clear();
    expect(buffer.isEmpty, isTrue);
  });

  test('notifies only on publish, once per batch of changes', () {
    final buffer = LogBuffer();
    var notifications = 0;
    buffer.addListener(() => notifications++);

    final before = buffer.version;
    buffer.add('one');
    buffer.add('two');
    expect(notifications, 0);
    expect(buffer.version, greaterThan(before));

    buffer.publish();
    buffer.publish();
    expect(notifications, 1);
  });

  test('filters lines by PC prefix', () {
    final lines = [
      '2026-01-01T00:00:00 INFO PC-001: Running script',
      '2026-01-01T00:00:00 INFO PC-0011: Running script',
      'ERROR PC-001: Script status: Cleanup.ps1 (ERROR)',
      '2026-01-01T00:00:00 INFO Starting remote deployment run',
    ];

    expect(filterLogLines(lines), lines);
    expect(filterLogLines(lines, selectedPc: 'PC-001'), [lines[0], lines[2]]);
  });
}
