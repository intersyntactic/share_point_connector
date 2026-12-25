import 'dart:convert';

import 'package:is_action_vocabulary/is_action_vocabulary.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_model_vocabulary/is_model_vocabulary.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart'
    show PersonAccounts, RuleName;
import 'package:is_node_vocabulary/testing.dart' show fixtureEntryId;
import 'package:is_outcome_vocabulary/is_outcome_vocabulary.dart';
import 'package:is_share_point_file_tools/is_share_point_file_tools.dart';
import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';
import 'package:test/test.dart';

/// Carries out each action as the airlock would under a rules table whose
/// one fetch row grants [grant] anywhere, beside [alsoRows]: a fetch no row
/// grants never runs, a granted one is answered with [response] as the
/// row's `keeps` lets it through, and any other action runs nothing. Keeps
/// each fetch it was asked for, and each it let through with the row that
/// granted it and the redirects it may follow.
final class _AirlockGranting {
  _AirlockGranting(
    GrantToFetch grant,
    this.response, {
    List<Rule> alsoRows = const [],
  }) : _rules = RulesVersion(
         fixtureEntryId('drive folder rules'),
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
               name: RuleName.parse('fetch-folder')!,
               where: const Anywhere(),
               grant: grant,
             ),
             ...alsoRows,
           ],
         )!,
       );

  final RulesVersion _rules;
  final WebResponse response;
  final asked = <WebFetch>[];
  final sent = <({WebFetch fetch, RuleName row, RedirectRule redirects})>[];

  Future<Outcome<O>> carryOut<O extends Object>(Action<O> action) async {
    final WebFetch fetch;
    if (action case FetchAction(fetch: final asked)) {
      fetch = asked;
    } else {
      return NothingRan('not a fetch: ${action.actionCase.wire}');
    }
    asked.add(fetch);
    final granted = _rules.fetchGrantFor(
      fetch.origin,
      fetch.path,
      GoesAsAccount(fetch.account ?? fail('a fetch with no account')),
      pooled: const {},
      at: null,
    );
    if (granted == null) return NothingRan('no grant reaches ${fetch.path}');
    if (!granted.keeps.pairsWith(fetch.keep)) {
      return NothingRan('the grant does not keep ${fetch.keep.name}');
    }
    sent.add((fetch: fetch, row: granted.row, redirects: granted.redirects));
    return switch (Ran(_kept(response, granted.keeps))) {
      final Outcome<O> ran => ran,
      _ => fail('a fetch answers a WebResponse'),
    };
  }
}

/// [response] as [keeps] lets it through: a text body under
/// [KeepsJsonFields] goes through the rule as a driver gives it.
WebResponse _kept(WebResponse response, ResponseBodyRule keeps) =>
    switch ((response, keeps)) {
      (
        SuccessfulResponse(:final status, body: TextBody(:final text)),
        final KeepsJsonFields fields,
      ) =>
        SuccessfulResponse(status, body: fields.keepFrom(utf8.encode(text))),
      _ => response,
    };

/// A 2xx answer carrying [body].
WebResponse _ok(ResponseBody body) => SuccessfulResponse(
  ResponseStatus.parse(200)! as SuccessfulStatus,
  body: body,
);

final _files = DriveFolder(
  drive: GraphId.parse('b!drive_1')!,
  folder: GraphId.parse('01FOLDER')!,
  account: Account.parse('cam-graph')!,
  filesServedFrom: HttpsOrigin.of(
    Origin.parse('https://enspyrco.sharepoint.com')!,
  )!,
);

/// The folder [folder] on [_files]' drive, read as [account].
DriveFolder _filesIn(String folder, {String account = 'cam-graph'}) =>
    DriveFolder(
      drive: _files.drive,
      folder: GraphId.parse(folder)!,
      account: Account.parse(account)!,
      filesServedFrom: _files.filesServedFrom,
    );

/// A world whose rules hold [grant], by default [_files]' listing grant.
_AirlockGranting _listingWorld(WebResponse response, {GrantToFetch? grant}) =>
    _AirlockGranting(grant ?? _files.listingGrant, response);

/// The fetch [tool] proposes: its expression is a record of literals, so
/// the record's entries are the `fetch` action's input.
WebFetch _proposedFetch(OneActionTool tool) {
  final steps = JsonObject.decode(jsonEncode(tool.toJson())).value('steps');
  final [_, action, expression] = steps.asList().toList();
  if (action.asString() != ActionCase.fetch.wire) {
    throw StateError('${tool.name} proposes ${action.asString()}, not fetch');
  }
  return WebFetch.fromJson(
    expression.asObject().object('recordOf').value('entries'),
  );
}

void main() {
  group('list_folder through the airlock', () {
    final fetch = _proposedFetch(_files.listingTool);

    Future<_AirlockGranting> send(_AirlockGranting world) async {
      await world.carryOut(FetchAction(fetch));
      return world;
    }

    test("is granted by the listing row, following no redirect", () async {
      final world = await send(
        _listingWorld(_ok(const TextBody('{"value": []}'))),
      );
      final granted = world.sent.single;
      expect(granted.row.toString(), 'fetch-folder');
      expect(granted.redirects, isA<FollowsNoRedirect>());
      expect(granted.fetch.account?.name, 'cam-graph');
      expect(granted.fetch.keep, BodyToKeep.text);
    });

    test('keeps only the shown fields, and says when Graph has more, '
        'never where', () {
      const graphPage =
          '{"@odata.nextLink": "https://graph.microsoft.com/v1.0/next?token=s3",'
          ' "value": ['
          '{"name": "Minutes", "size": 0, '
          '"lastModifiedDateTime": "2026-11-20T09:00:00Z", '
          '"folder": {"childCount": 3, "view": {}}, "webUrl": "https://x"},'
          '{"name": "Report.docx", "size": 2048, '
          '"@microsoft.graph.downloadUrl": "https://dl", '
          '"lastModifiedDateTime": "2026-11-19T22:14:03Z", "file": {}}]}';
      final kept = _kept(
        _ok(const TextBody(graphPage)),
        _files.listingGrant.keeps,
      );
      expect(
        kept,
        isA<SuccessfulResponse>().having(
          (r) => r.body,
          'body',
          isA<TextBody>().having((b) => jsonDecode(b.text), 'json', {
            '@morePages': true,
            'value': [
              {
                'folder': {'childCount': 3},
                'lastModifiedDateTime': '2026-11-20T09:00:00Z',
                'name': 'Minutes',
                'size': 0,
              },
              {
                'lastModifiedDateTime': '2026-11-19T22:14:03Z',
                'name': 'Report.docx',
                'size': 2048,
              },
            ],
          }),
        ),
      );
    });

    test("another folder's grant is never sent", () async {
      final world = await send(
        _listingWorld(
          _ok(const TextBody('{"value": []}')),
          grant: _filesIn('01OTHER').listingGrant,
        ),
      );
      expect(world.sent, isEmpty);
    });

    test('a grant to another account is never sent', () async {
      final world = await send(
        _listingWorld(
          _ok(const TextBody('{"value": []}')),
          grant: _filesIn('01FOLDER', account: 'other-graph').listingGrant,
        ),
      );
      expect(world.sent, isEmpty);
    });
  });

  group('listingTool', () {
    final tool = _files.listingTool;
    final fetch = _proposedFetch(tool);

    test('reads back the same from its JSON on the wire', () {
      final json = JsonObject.decode(jsonEncode(tool.toJson()));
      final parsed = OneActionTool.parse(
        VouchedJsonValue.notWrittenBySender(json),
        check: ProposalCheck.none,
      );
      expect(parsed, isNotNull);
      expect(jsonEncode(parsed!.toJson()), jsonEncode(tool.toJson()));
      expect(json.raw('steps'), [
        'propose',
        'fetch',
        {
          'recordOf': {
            'entries': {
              'origin': 'https://graph.microsoft.com',
              'path':
                  r'/v1.0/drives/b!drive_1/items/01FOLDER/children'
                  r'?$select=name,size,lastModifiedDateTime,folder',
              'account': 'cam-graph',
              'keep': 'text',
            },
          },
        },
      ]);
    });

    test('takes nothing from the model', () {
      expect(jsonEncode(tool.input.schema), jsonEncode(Input.none.schema));
    });

    test('says that it returns only the first page', () {
      expect(
        tool.description,
        endsWith(
          'Returns the first page only. `@morePages` is true when the '
          'folder has more items than shown.',
        ),
      );
    });

    bool reaches(GrantToFetch grant, WebPath path) =>
        grant.from.redirectsFor(fetch.origin, path) != null;

    test("fetches a path its own grant matches, and another folder's "
        "doesn't", () {
      expect(fetch.origin.toString(), 'https://graph.microsoft.com');
      expect(fetch.account, _files.account);
      expect(reaches(_files.listingGrant, fetch.path), isTrue);
      expect(reaches(_filesIn('01OTHER').listingGrant, fetch.path), isFalse);
    });

    test('its grant reaches no file in the folder', () {
      final file = WebPath.parse(
        '/v1.0/drives/b!drive_1/items/01FOLDER:/Report.docx:/content',
      )!;
      expect(reaches(_files.listingGrant, file), isFalse);
    });

    test('its grant refuses a listing with no \$select, or any field not '
        'shown', () {
      const listing = '/v1.0/drives/b!drive_1/items/01FOLDER/children';
      expect(reaches(_files.listingGrant, WebPath.parse(listing)!), isFalse);
      for (final fields in [
        'name,content.downloadUrl',
        '*',
        'name,@microsoft.graph.downloadUrl',
        'content.*',
        'name,downloadUrl',
        'name,webUrl',
        '',
      ]) {
        final path = WebPath.parse(
          '$listing?\$select=${Uri.encodeQueryComponent(fields)}',
        )!;
        expect(reaches(_files.listingGrant, path), isFalse, reason: fields);
      }
    });

    test("its grant doesn't reach the drive's root", () {
      final root = WebPath.parse('/v1.0/drives/b!drive_1/root/children')!;
      expect(reaches(_files.listingGrant, root), isFalse);
    });
  });

  group('grants', () {
    test('listingGrant spells the listing on the wire, keeping only its '
        'fields and whether there are more, read back the same', () {
      final grant = _files.listingGrant;
      final json = JsonObject.decode(jsonEncode(grant.toJson()));
      expect(json.raw('from'), {
        'kind': 'pathsMatching',
        'origin': 'https://graph.microsoft.com',
        'patterns': [
          {
            'path': '/v1.0/drives/b!drive_1/items/01FOLDER/children',
            'queryOptions': [
              {
                'name': r'$select',
                'presence': 'mustCarry',
                'wordsFrom': unorderedEquals([
                  'name',
                  'size',
                  'lastModifiedDateTime',
                  'folder',
                ]),
              },
            ],
          },
        ],
      });
      expect(json.raw('keeps'), _keepsOnTheWire);
      expect(GrantToFetch.fromJson(json, 'grant'), grant);
    });
  });
}

/// The listing grant's `keeps`, as the wire spells it.
const _keepsOnTheWire = {
  'fields': {
    'value': {
      'folder': {'childCount': true},
      'lastModifiedDateTime': true,
      'name': true,
      'size': true,
    },
  },
  'morePages': true,
  'rule': 'jsonFields',
};
