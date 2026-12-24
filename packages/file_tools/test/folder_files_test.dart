import 'dart:convert';

import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_action_vocabulary/is_action_vocabulary.dart';
import 'package:is_content_id/is_content_id.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_model_vocabulary/is_model_vocabulary.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart'
    show PersonAccounts, RuleName;
import 'package:is_node_vocabulary/testing.dart' show fixtureEntryId;
import 'package:is_share_point_file_tools/is_share_point_file_tools.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_tool_expression_language/is_tool_expression_language.dart';
import 'package:is_trajectory_os_user_vocabulary/is_trajectory_os_user_vocabulary.dart'
    show NumberedSuit;
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';
import 'package:test/test.dart';

final _graph = Origin.parse('https://graph.microsoft.com')!;
final _tenant = HttpsOrigin.of(
  Origin.parse('https://enspyrco.sharepoint.com')!,
)!;

final _files = DriveFolder(
  drive: GraphId.parse('b!drive_1')!,
  folder: GraphId.parse('01FOLDER')!,
  account: Account.parse('ens-cam-graph')!,
  filesServedFrom: _tenant,
);

const _kind = FileKind.wordDocument;
final _suit = NumberedSuit.parse('ens-suit-1')!;
final _hash = ObjectId.of(utf8.encode('a built document'));

/// Every row the folder's three tools need, covering any trajectory.
List<Rule> _folderRows(DriveFolder files) => [
  MayFetch(
    name: RuleName.parse('list-folder')!,
    where: const Anywhere(),
    grant: files.listingGrant,
  ),
  MayFetch(
    name: RuleName.parse('fetch-documents')!,
    where: const Anywhere(),
    grant: files.fileFetchGrant(_kind),
  ),
  MayFollowRedirect(
    name: RuleName.parse('signed-downloads')!,
    where: const Anywhere(),
    to: files.fileRedirect,
  ),
  MayCreateFromBuiltFile(
    name: RuleName.parse('put-documents')!,
    where: const Anywhere(),
    grant: files.fileCreateGrant(_kind),
  ),
];

RulesVersion _rules(List<Rule> rows) => RulesVersion(
  fixtureEntryId('folder files rules'),
  RulesTable.of(
    startingModel: ModelAndAccount(
      account: Account.parse('claude-team')!,
      model: ModelName.parse('claude-opus-5-5')!,
    ),
    askWhetherToGoOn: AskWhetherToGoOnText.parse(
      'Go on for ${AskWhetherToGoOnText.placeholder} more rounds?',
    )!,
    people: PersonAccounts.of(const {}),
    rules: rows,
  )!,
);

final _folder = _rules(_folderRows(_files));

/// What [tool] proposes for a call with [input], read as agent_loop reads
/// it: the call's arguments, the expression evaluated, and the result read
/// as an action. A string when any step refuses, saying which.
Object _proposed(OneActionTool tool, Map<String, Object?> input) {
  final arguments = tool.argumentsFor(JsonObject.of(input));
  return switch (evaluate(tool.actionInput, arguments: arguments)) {
    Refused(:final reason) => 'refused by the expression: $reason',
    Evaluated(:final value) => switch (Action.read(
      JsonObject.of({'action': tool.action.value, 'input': value.toJson()}),
    )) {
      NotAnAction(:final why) => 'not an action: $why',
      final Action action => action,
    },
  };
}

WebFetch _fetch(Map<String, Object?> input) =>
    switch (_proposed(_files.fetchFileTool(_kind), input)) {
      FetchAction(:final fetch) => fetch,
      final other => fail('$other'),
    };

ProposedRequest _put(Map<String, Object?> input) =>
    switch (_proposed(_files.putFileTool(_kind), input)) {
      MakeWebRequestsAction(:final requests) => requests.requests.single,
      final other => fail('$other'),
    };

void main() {
  group('fetch_file', () {
    test('proposes a GET of {name}.docx in the folder, as the account, '
        'saved to a file by its hash', () {
      final fetch = _fetch({'name': 'Site report'});
      expect(fetch.origin, _graph);
      expect(
        fetch.path.value,
        '/v1.0/drives/b!drive_1/items/01FOLDER:/Site%20report.docx:/content',
      );
      expect(fetch.account?.name, 'ens-cam-graph');
      expect(fetch.keep, BodyToKeep.none);
      expect(fetch.keepTo, const FileByHash());
    });

    test(
      'is granted a save by its row, following one redirect to the '
      "tenant's signed download, and is granted as the airlock grants it",
      () {
        final fetch = _fetch({'name': 'Site report'});
        final granted = _folder.savingToFileGrantFor(
          fetch.origin,
          fetch.path,
          GoesAsAccount(fetch.account!),
          pooled: const {},
          at: null,
        )!;
        expect(granted.row.toString(), 'fetch-documents');
        expect(granted.saves.mostBytes, fileAtMost);
        expect(granted.redirects, _files.fileRedirect);
        expect(
          GrantedRequest.savingToFile(
            fetch.asRequest,
            granted.redirects,
            saves: granted.saves,
            suit: _suit,
          ),
          isNotNull,
        );
      },
    );

    test('a plain fetch of the same file is never granted, so its bytes '
        "can't come back through a fetch's keeps", () {
      final fetch = _fetch({'name': 'Site report'});
      expect(
        _folder.fetchGrantFor(
          fetch.origin,
          fetch.path,
          GoesAsAccount(fetch.account!),
          pooled: const {},
          at: null,
        ),
        isNull,
      );
    });

    test("its grant doesn't reach another extension, another folder, the "
        'item itself, or the listing', () {
      final grant = _files.fileFetchGrant(_kind);
      bool reaches(String path) =>
          grant.from.redirectsFor(
            _graph,
            WebPath.parse('/v1.0/drives/b!drive_1/items/$path')!,
          ) !=
          null;
      expect(reaches('01FOLDER:/Site%20report.docx:/content'), isTrue);
      expect(reaches('01FOLDER:/Site%20report.xlsx:/content'), isFalse);
      expect(reaches('01FOLDER:/Site%20report.docx'), isFalse);
      expect(reaches('01OTHER:/Site%20report.docx:/content'), isFalse);
      expect(reaches('01FOLDER/children'), isFalse);
    });

    test('says it answers a hash, never the contents', () {
      final description = _files.fetchFileTool(_kind).description;
      expect(description, contains('sha256'));
      expect(description, contains('never its contents'));
    });
  });

  group('put_file', () {
    final sha256 = _hash.hex;

    test('proposes a create-only PUT of the built file to {name}.docx in the '
        'folder, as the account', () {
      final put = _put({'sha256': sha256, 'name': 'Summary'});
      expect(put.origin, _graph);
      expect(put.method, Method.put);
      expect(
        put.path.value,
        '/v1.0/drives/b!drive_1/items/01FOLDER:/Summary.docx:/content'
        '?%40microsoft.graph.conflictBehavior=fail',
      );
      expect(put.account?.name, 'ens-cam-graph');
      expect(put.body, BuiltFile(_hash, _kind.contentType));
      expect(put.keep, BodyToKeep.text);
    });

    test('is granted by its row as the account, following no redirect, and '
        'is granted as the airlock grants it', () {
      final put = _put({'sha256': sha256, 'name': 'Summary'});
      final granted = _folder.createFromBuiltFileGrantFor(
        put.origin,
        put.path,
        method: ChangingMethod.put,
        pooled: const {},
        at: null,
      )!;
      expect(granted.row.toString(), 'put-documents');
      expect(granted.account, put.account);
      expect(granted.sendsBuiltFile.mostBytes, fileAtMost);
      expect(
        GrantedRequest.sendingBuiltFile(
          put,
          const FollowsNoRedirect(),
          sends: granted.sendsBuiltFile,
          keeps: granted.keeps,
          suit: _suit,
        ),
        isNotNull,
      );
    });

    test('keeps only the new file\'s name, size and link of the answer, '
        'never its download link', () {
      final grant = _files.fileCreateGrant(_kind);
      final kept = grant.keeps.keepFrom(
        utf8.encode(
          jsonEncode({
            'name': 'Summary.docx',
            'size': 4096,
            'webUrl': 'https://enspyrco.sharepoint.com/x',
            '@microsoft.graph.downloadUrl': 'https://enspyrco.sharepoint.com/d',
            'id': '01NEW',
          }),
        ),
      );
      expect(
        kept,
        isA<TextBody>().having((b) => jsonDecode(b.text), 'json', {
          'name': 'Summary.docx',
          'size': 4096,
          'webUrl': 'https://enspyrco.sharepoint.com/x',
        }),
      );
    });

    test("its grant doesn't reach a write that may replace a file, or "
        'another extension or folder', () {
      final grant = _files.fileCreateGrant(_kind);
      bool covers(String path) => grant.covers(
        _graph,
        WebPath.parse('/v1.0/drives/b!drive_1/items/$path')!,
      );
      const createOnly = '?%40microsoft.graph.conflictBehavior=fail';
      expect(covers('01FOLDER:/Summary.docx:/content$createOnly'), isTrue);
      expect(covers('01FOLDER:/Summary.docx:/content'), isFalse);
      expect(
        covers(
          '01FOLDER:/Summary.docx:/content'
          '?%40microsoft.graph.conflictBehavior=replace',
        ),
        isFalse,
      );
      expect(covers('01FOLDER:/Summary.xlsx:/content$createOnly'), isFalse);
      expect(covers('01OTHER:/Summary.docx:/content$createOnly'), isFalse);
    });

    test('refuses a hash that is not 64 characters, or not lower-case hex', () {
      expect(
        () => _files
            .putFileTool(_kind)
            .argumentsFor(JsonObject.of({'sha256': 'abc', 'name': 'a'})),
        throwsA(isA<JsonFieldException>()),
      );
      expect(
        _proposed(_files.putFileTool(_kind), {
          'sha256': sha256.toUpperCase(),
          'name': 'a',
        }),
        allOf(isA<String>(), startsWith('not an action')),
      );
      expect(
        _proposed(_files.putFileTool(_kind), {'sha256': 'g' * 64, 'name': 'a'}),
        allOf(isA<String>(), startsWith('not an action')),
      );
    });

    test('says it never replaces a file', () {
      expect(
        _files.putFileTool(_kind).description,
        contains('It never replaces a file'),
      );
    });
  });

  group('a name', () {
    test('is encoded into its one segment, or refused, never sent as '
        'structure, by both tools', () {
      for (final (name, segment) in [
        ('50% done', '50%25%20done'),
        ('Q3 [draft]', 'Q3%20%5Bdraft%5D'),
      ]) {
        expect(
          _fetch({'name': name}).path.value,
          endsWith(':/$segment.docx:/content'),
          reason: name,
        );
        expect(
          _put({'sha256': _hash.hex, 'name': name}).path.value,
          contains(':/$segment.docx:/content?'),
          reason: name,
        );
      }
      for (final name in [
        '..',
        '.',
        'a/b',
        r'a\b',
        'a:b',
        'a%2Fb',
        'a%5Cb',
        'a%252Fb',
        // A server that decodes `%3F` before reading the path would start
        // the query inside the name, leaving conflictBehavior unread.
        'a?b',
        'a#b',
        'a∕b',
        'a／b',
        'a\u0000b',
        'a﻿b',
      ]) {
        for (final (tool, input) in [
          (_files.fetchFileTool(_kind), {'name': name}),
          (_files.putFileTool(_kind), {'sha256': _hash.hex, 'name': name}),
        ]) {
          expect(
            _proposed(tool, input),
            allOf(isA<String>(), contains('is not a path segment')),
            reason: '${tool.name.value}: $name',
          );
        }
      }
    });
  });

  group('the folder', () {
    test("its rows sit in one table: none competes with another's request", () {
      expect(_folder.rules.rules, hasLength(4));
    });

    test('each row reads back the same through the rules file reader', () {
      for (final row in _folderRows(_files)) {
        final json = JsonObject.decode(jsonEncode(row.toJson()));
        expect(
          jsonEncode(Rule.fromJson(json, 'rules[0]').toJson()),
          jsonEncode(row.toJson()),
          reason: row.name.toString(),
        );
      }
    });

    test('each tool reads back the same from its JSON on the wire', () {
      for (final tool in [
        _files.listingTool,
        _files.fetchFileTool(_kind),
        _files.putFileTool(_kind),
      ]) {
        final json = JsonObject.decode(jsonEncode(tool.toJson()));
        final parsed = OneActionTool.parse(
          VouchedJsonValue.notWrittenBySender(json),
          check: ProposalCheck.none,
        );
        expect(
          jsonEncode(parsed?.toJson()),
          jsonEncode(tool.toJson()),
          reason: tool.name.value,
        );
      }
    });

    test('each grant reads back the same from its JSON on the wire', () {
      final fetch = _files.fileFetchGrant(_kind);
      expect(
        GrantToFetch.fromJson(
          JsonObject.decode(jsonEncode(fetch.toJson())),
          'grant',
        ),
        fetch,
      );
      final create = _files.fileCreateGrant(_kind);
      expect(
        GrantToCreateFromBuiltFile.fromJson(
          JsonObject.decode(jsonEncode(create.toJson())),
          'grant',
        ),
        create,
      );
    });
  });
}
