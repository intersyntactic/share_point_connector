/// Prints the flight rules one folder's listing needs: the tool, and the
/// row whose grant lets it fetch the listing and nothing else, from the same
/// ids:
///
///     dart run is_share_point_reading:listing_rules <drive> <folder> <account> <row>
///
/// `givenTools` goes in a trajectory's makeup, and `rules` is one row of the
/// live rules table, named `<row>` and covering any trajectory.
/// Exits 64 when an argument isn't a Graph id, an account or a row's name,
/// saying which.
library;

import 'dart:convert';
import 'dart:io';

import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_share_point_reading/is_share_point_reading.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart' show RuleName;
import 'package:is_account_vocabulary/is_account_vocabulary.dart';

void main(List<String> args) {
  final (files, row) = switch (args) {
    [final drive, final folder, final account, final row] => switch ((
      GraphId.parse(drive),
      GraphId.parse(folder),
      Account.parse(account),
      RuleName.parse(row),
    )) {
      (final drive?, final folder?, final account?, final row?) => (
        DriveFolder(drive: drive, folder: folder, account: account),
        row,
      ),
      (null, _, _, _) => _usage('$drive is not a Graph drive id'),
      (_, null, _, _) => _usage('$folder is not a Graph item id'),
      (_, _, null, _) => _usage('$account is not an account name'),
      (_, _, _, null) => _usage(
        '$row is not a row name: a lower-case letter, then lower-case '
        'letters, digits or hyphens',
      ),
    },
    _ => _usage('takes four arguments'),
  };
  if (files == null || row == null) return;
  stdout.writeln(
    const JsonEncoder.withIndent('  ').convert({
      'givenTools': [files.listingTool.toJson()],
      'rules': [
        MayFetch(
          name: row,
          where: const Anywhere(),
          grant: files.listingGrant,
        ).toJson(),
      ],
    }),
  );
}

(Null, Null) _usage(String why) {
  stderr.writeln('listing_rules: $why');
  stderr.writeln('usage: listing_rules <drive> <folder> <account> <row>');
  exitCode = 64;
  return (null, null);
}
