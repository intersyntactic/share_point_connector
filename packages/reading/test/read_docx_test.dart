import 'dart:convert';

import 'package:checked_json/checked_json.dart';
import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_docx_module/is_docx_module.dart'
    show backslashEscapingSentence;
import 'package:is_action_vocabulary/is_action_vocabulary.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_model_vocabulary/is_model_vocabulary.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart'
    show PersonAccounts, RuleName;
import 'package:is_node_vocabulary/testing.dart' show fixtureEntryId;
import 'package:is_share_point_reading/is_share_point_reading.dart';
import 'package:is_tool_expression_language/is_tool_expression_language.dart';
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';
import 'package:test/test.dart';

final _files = DriveFolder(
  drive: GraphId.parse('b!drive_1')!,
  folder: GraphId.parse('01FOLDER')!,
  account: Account.parse('ens-cam-docx-reader')!,
);

final _reader = DocxModuleVersion.parse('0.3.0')!;
final _tool = _files.readDocxTool(reader: _reader);

/// What [_tool] proposes for a call with [input], read as agent_loop reads
/// it: the call's arguments, the expression evaluated, and the result read
/// as an action. A string when any step refuses, saying which.
Object _proposed(Map<String, Object?> input) {
  final arguments = _tool.argumentsFor(JsonObject.of(input));
  return switch (evaluate(_tool.actionInput, arguments: arguments)) {
    Refused(:final reason) => 'refused by the expression: $reason',
    Evaluated(:final value) => switch (Action.read(
      JsonObject.of({'action': _tool.action.value, 'input': value.toJson()}),
    )) {
      FetchAction(:final fetch) => fetch,
      NotAnAction(:final why) => 'not an action: $why',
      final Action other => 'another action: ${other.actionCase.wire}',
    },
  };
}

WebFetch _fetch(Map<String, Object?> input) => switch (_proposed(input)) {
  final WebFetch fetch => fetch,
  final why => fail('$why'),
};

/// Rules whose one row is [grant], covering any trajectory.
RulesVersion _rules(GrantToFetch grant) => RulesVersion(
  fixtureEntryId('read_docx rules'),
  RulesTable.of(
    startingModel: ModelAndAccount(
      account: Account.parse('claude-team')!,
      model: ModelName.parse('claude-opus-5-5')!,
    ),
    askWhetherToGoOn: AskWhetherToGoOnText.parse(
      'Go on for ${AskWhetherToGoOnText.placeholder} more rounds?',
    )!,
    people: PersonAccounts.of(const {}),
    rules: [
      MayFetch(
        name: RuleName.parse('read-documents')!,
        where: const Anywhere(),
        grant: grant,
      ),
    ],
  )!,
);

void main() {
  group('read_docx proposes', () {
    test('a fetch of {name}.docx in the folder, as the reader, keeping only '
        'a window of its text', () {
      final fetch = _fetch({'name': 'Site report'});
      expect(fetch.origin.toString(), 'https://graph.microsoft.com');
      expect(
        fetch.path.value,
        '/v1.0/drives/b!drive_1/items/01FOLDER:/Site%20report.docx:/content',
      );
      expect(fetch.account?.name, 'ens-cam-docx-reader');
      expect(fetch.keep, BodyToKeep.none);
      final window = fetch.readAs!;
      expect(
        (window.offset, window.maxChars, window.readerVersion.value),
        (0, readDocxByDefault, '0.3.0'),
      );
    });

    test('the offset and maxChars the model asks for', () {
      final window = _fetch({'name': 'a', 'offset': 40000, 'maxChars': 5000})
          .readAs!;
      expect((window.offset, window.maxChars), (40000, 5000));
    });

    test('nothing past maxChars at most', () {
      expect(
        () => _tool.argumentsFor(
          JsonObject.of({'name': 'a', 'maxChars': readDocxAtMost + 1}),
        ),
        throwsA(isA<JsonFieldException>()),
      );
    });

    test('characters a name could use to leave the folder are encoded or '
        'refused, never sent as structure', () {
      // Encoded, so each stays inside its one segment.
      for (final (name, segment) in [
        ('a?b', 'a%3Fb'),
        ('a#b', 'a%23b'),
        ('50% done', '50%25%20done'),
      ]) {
        expect(
          _fetch({'name': name}).path.value,
          endsWith(':/$segment.docx:/content'),
          reason: name,
        );
      }
      // Refused outright: what Graph reads as a separator or a step up.
      for (final name in [
        '..',
        '.',
        'a/b',
        r'a\b',
        'a:b',
        'a%2Fb',
        'a%5Cb',
        'a%252Fb',
        'a∕b',
        'a／b',
        'a\u0000b',
        'a﻿b',
      ]) {
        expect(
          _proposed({'name': name}),
          allOf(isA<String>(), contains('is not a path segment')),
          reason: name,
        );
      }
    });
  });

  group('wordTextGrant', () {
    final grant = _files.wordTextGrant(reader: _reader);

    test('grants the read the tool proposes, with the reader and cap it '
        'names', () {
      final fetch = _fetch({'name': 'Site report'});
      final granted = _rules(grant).readingWordTextGrantFor(
        fetch.origin,
        fetch.path,
        GoesAsAccount(fetch.account!),
        pooled: const {},
        at: null,
      );
      expect(granted, isNotNull);
      expect(granted!.reads.readerVersion, _reader);
      expect(granted.reads.mostChars, readDocxAtMost);
    });

    test("doesn't reach a file that isn't .docx, another folder, or the "
        'listing', () {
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

    test('answers only a fetch that reads Word text: a plain fetch at the '
        "same path isn't granted", () {
      final fetch = _fetch({'name': 'Site report'});
      expect(
        _rules(grant).fetchGrantFor(
          fetch.origin,
          fetch.path,
          GoesAsAccount(fetch.account!),
          pooled: const {},
          at: null,
        ),
        isNull,
      );
    });

    test("carries the docx reader's escaping sentence word for word", () {
      expect(_tool.description, contains(backslashEscapingSentence));
    });

    test('tells the model to start again when the fingerprint changes', () {
      expect(
        _tool.description,
        contains(
          'If a later read gives a different fingerprint, the document has '
          'changed since: start again from offset 0.',
        ),
      );
    });

    test('lets a fetch that reads no text keep nothing of a document', () {
      // A fetch for the bytes is refused by the row's keeps.
      expect(grant.keeps.pairsWith(BodyToKeep.bytes), isFalse);
      // A fetch for text keeps only a field no Word document has.
      expect(grant.keeps.pairsWith(BodyToKeep.text), isTrue);
      expect(grant.keeps, isA<KeepsJsonFields>());
    });

    test('reads back the same from its JSON on the wire', () {
      final json = JsonObject.decode(jsonEncode(grant.toJson()));
      expect(json.raw('from'), {
        'kind': 'pathsMatching',
        'origin': 'https://graph.microsoft.com',
        'patterns': [
          {
            'path':
                '/v1.0/drives/b!drive_1/items/01FOLDER:/{name}.docx:/content',
            'queryOptions': <Object?>[],
          },
        ],
      });
      expect(GrantToFetch.fromJson(json, 'grant'), grant);
    });
  });
}

final _graph = Origin.parse('https://graph.microsoft.com')!;
