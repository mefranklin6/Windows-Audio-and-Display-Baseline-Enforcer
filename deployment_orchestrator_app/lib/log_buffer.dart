import 'package:flutter/foundation.dart';

/// The in-app copy of the operation log.
///
/// Lines are stored individually and capped, so a large run neither copies
/// the whole log on every line nor grows memory without bound. The log file
/// on disk is always the complete record.
///
/// [add] does not notify listeners. Call [publish] (the page does this on a
/// short timer) so a burst of lines causes one rebuild, not one per line.
class LogBuffer extends ChangeNotifier {
  LogBuffer({this.maxLines = defaultMaxLines})
    : assert(maxLines > 0, 'maxLines must be positive');

  static const int defaultMaxLines = 50000;

  final int maxLines;
  final List<String> _lines = <String>[];
  int _start = 0;
  int _trimmed = 0;
  int _version = 0;
  bool _dirty = false;

  /// Lines currently held, oldest first.
  List<String> get lines => List<String>.unmodifiable(_lines.sublist(_start));

  int get length => _lines.length - _start;

  bool get isEmpty => length == 0;

  bool get isNotEmpty => !isEmpty;

  /// How many of the oldest lines were dropped to stay under [maxLines].
  int get trimmedLineCount => _trimmed;

  /// Changes whenever the content changes, so callers can cache work.
  int get version => _version;

  void add(String line) {
    // A multi-line message is stored line by line so filtering and the
    // per-line log view stay accurate.
    if (line.contains('\n')) {
      for (final part in line.split('\n')) {
        _addOne(part);
      }
    } else {
      _addOne(line);
    }
    _changed();
  }

  void addAll(Iterable<String> lines) {
    var any = false;
    for (final line in lines) {
      for (final part in line.split('\n')) {
        _addOne(part);
      }
      any = true;
    }
    if (any) _changed();
  }

  /// Replaces every line, for example with the contents of the log file.
  void replaceAll(Iterable<String> lines) {
    _lines.clear();
    _start = 0;
    _trimmed = 0;
    addAll(lines);
    _changed();
  }

  void clear() {
    if (_lines.isEmpty && _trimmed == 0) return;
    _lines.clear();
    _start = 0;
    _trimmed = 0;
    _changed();
  }

  /// Notifies listeners if anything changed since the last call.
  void publish() {
    if (!_dirty) return;
    _dirty = false;
    notifyListeners();
  }

  String join([String separator = '\n']) =>
      _lines.sublist(_start).join(separator);

  void _addOne(String line) {
    _lines.add(line);
    if (_lines.length - _start > maxLines) {
      _start++;
      _trimmed++;
      // Compact occasionally rather than shifting the list on every line.
      if (_start >= maxLines ~/ 4 + 1) {
        _lines.removeRange(0, _start);
        _start = 0;
      }
    }
  }

  void _changed() {
    _version++;
    _dirty = true;
  }
}

/// Returns the lines that mention [selectedPc] as a `<pc>:` prefix, or every
/// line when no PC is selected.
List<String> filterLogLines(List<String> lines, {String? selectedPc}) {
  if (selectedPc == null) return lines;
  final pcMarker = RegExp('(?:^|\\s)${RegExp.escape(selectedPc)}:');
  return [
    for (final line in lines)
      if (pcMarker.hasMatch(line)) line,
  ];
}
