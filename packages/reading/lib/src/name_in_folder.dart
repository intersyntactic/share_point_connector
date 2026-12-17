/// One name in one folder, a file's or a folder's, such as
/// `Incident report.docx`: never a path, so it can only name something in
/// the folder a tool was given.
final class NameInFolder {
  const NameInFolder._(this.value);

  /// [raw] as a name in a folder, or null when it is empty, all spaces, `.`
  /// or `..`, or holds a `/`, a `\` or a control character.
  static NameInFolder? parse(String raw) {
    if (raw.trim().isEmpty || raw == '.' || raw == '..') return null;
    if (_notInAName.hasMatch(raw)) return null;
    return NameInFolder._(raw);
  }

  final String value;

  @override
  bool operator ==(Object other) =>
      other is NameInFolder && other.value == value;

  @override
  int get hashCode => value.hashCode;

  @override
  String toString() => value;
}

final _notInAName = RegExp(r'[/\\\x00-\x1f\x7f]');
