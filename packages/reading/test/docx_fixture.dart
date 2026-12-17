import 'package:archive/archive.dart';

const _w = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const _mc = 'http://schemas.openxmlformats.org/markup-compatibility/2006';
const _rel =
    'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

/// A `.docx` whose body is [body], with the other parts given, each found
/// through the main part's relationships. [relationships] are more of the
/// main part's, [files] more parts by name, and [contentTypes] the
/// `[Content_Types].xml` entries.
List<int> docx(
  String body, {
  String? styles,
  String? numbering,
  String? footnotes,
  String? endnotes,
  String? comments,
  String main = 'word/document.xml',
  String relationships = '',
  Map<String, List<int>> files = const {},
  String? contentTypes,
}) {
  final parts = {
    'styles': ?styles,
    'numbering': ?numbering,
    'footnotes': ?footnotes,
    'endnotes': ?endnotes,
    'comments': ?comments,
  };
  final archive = Archive()
    ..add(
      ArchiveFile.string(
        '_rels/.rels',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '<Relationship Id="r1" Type="$_rel/officeDocument" Target="/$main"/>'
            '</Relationships>',
      ),
    )
    ..add(
      ArchiveFile.string(
        main,
        '<w:document xmlns:w="$_w" xmlns:mc="$_mc"><w:body>$body</w:body></w:document>',
      ),
    )
    ..add(
      ArchiveFile.string(
        'word/_rels/${main.split('/').last}.rels',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
            '${[for (final kind in parts.keys) '<Relationship Id="$kind" Type="$_rel/$kind" Target="$kind.xml"/>'].join()}'
            '$relationships'
            '</Relationships>',
      ),
    );
  for (final MapEntry(:key, :value) in parts.entries) {
    archive.add(ArchiveFile.string('word/$key.xml', value));
  }
  for (final MapEntry(:key, :value) in files.entries) {
    archive.add(ArchiveFile.bytes(key, value));
  }
  if (contentTypes != null) {
    archive.add(
      ArchiveFile.string(
        '[Content_Types].xml',
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '$contentTypes</Types>',
      ),
    );
  }
  return ZipEncoder().encode(archive);
}

/// A paragraph holding [runs], with [properties] in its `w:pPr`.
String p(String runs, {String properties = ''}) =>
    '<w:p><w:pPr>$properties</w:pPr>$runs</w:p>';

/// A run of [text], spaces kept.
String r(String text) => '<w:r><w:t xml:space="preserve">$text</w:t></w:r>';
