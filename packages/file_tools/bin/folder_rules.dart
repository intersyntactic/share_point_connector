/// Prints the flight rules one folder's Word documents need: the tools, and
/// the rows whose grants let them list the folder, fetch a document to a
/// file, follow Graph's redirect to the signed download, and create a
/// document from a built file, all from the same ids:
///
///     dart run is_share_point_file_tools:folder_rules <drive> <folder> <account> <files-served-from> <row>
///
/// `<files-served-from>` is the tenant's site, such as
/// `https://contoso.sharepoint.com`. `givenTools` goes in a trajectory's
/// makeup, and `rules` are rows of the live rules table, named `<row>-list`,
/// `<row>-fetch`, `<row>-redirect` and `<row>-put`, each covering any
/// trajectory. Exits 64 when an argument isn't a Graph id, an account, an
/// https site or a row's name, saying which.
library;

import 'dart:convert';
import 'dart:io';

import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart' show RuleName;
import 'package:is_share_point_file_tools/is_share_point_file_tools.dart';
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';

void main(List<String> args) {
  final (files, row) = switch (args) {
    [final drive, final folder, final account, final site, final row] =>
      switch ((
        GraphId.parse(drive),
        GraphId.parse(folder),
        Account.parse(account),
        _httpsSite(site),
        RuleName.parse(row),
      )) {
        (
          final drive?,
          final folder?,
          final account?,
          final site?,
          final row?,
        ) =>
          (
            DriveFolder(
              drive: drive,
              folder: folder,
              account: account,
              filesServedFrom: site,
            ),
            row,
          ),
        (null, _, _, _, _) => _usage('$drive is not a Graph drive id'),
        (_, null, _, _, _) => _usage('$folder is not a Graph item id'),
        (_, _, null, _, _) => _usage('$account is not an account name'),
        (_, _, _, null, _) => _usage(
          '$site is not an https site, such as https://contoso.sharepoint.com',
        ),
        (_, _, _, _, null) => _usage(
          '$row is not a row name: a lower-case letter, then lower-case '
          'letters, digits or hyphens',
        ),
      },
    _ => _usage('takes five arguments'),
  };
  if (files == null || row == null) return;
  const kind = FileKind.wordDocument;
  RuleName named(String suffix) => RuleName.parse('$row-$suffix')!;
  stdout.writeln(
    const JsonEncoder.withIndent('  ').convert({
      'givenTools': [
        files.listingTool.toJson(),
        files.fetchFileTool(kind).toJson(),
        files.putFileTool(kind).toJson(),
      ],
      'rules': [
        MayFetch(
          name: named('list'),
          where: const Anywhere(),
          grant: files.listingGrant,
        ).toJson(),
        MayFetch(
          name: named('fetch'),
          where: const Anywhere(),
          grant: files.fileFetchGrant(kind),
        ).toJson(),
        MayFollowRedirect(
          name: named('redirect'),
          where: const Anywhere(),
          to: files.fileRedirect,
        ).toJson(),
        MayCreateFromBuiltFile(
          name: named('put'),
          where: const Anywhere(),
          grant: files.fileCreateGrant(kind),
        ).toJson(),
      ],
    }),
  );
}

/// [raw] as an https site, or null when it is no site or not https.
HttpsOrigin? _httpsSite(String raw) => switch (Origin.parse(raw)) {
  final origin? => HttpsOrigin.of(origin),
  null => null,
};

(Null, Null) _usage(String why) {
  stderr.writeln('folder_rules: $why');
  stderr.writeln(
    'usage: folder_rules <drive> <folder> <account> <files-served-from> <row>',
  );
  exitCode = 64;
  return (null, null);
}
