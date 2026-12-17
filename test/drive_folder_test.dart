import 'dart:convert';
import 'dart:typed_data';

import 'package:is_action_vocabulary/is_action_vocabulary.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_model_vocabulary/is_model_vocabulary.dart';
import 'package:is_node_vocabulary/is_node_vocabulary.dart'
    show PersonAccounts, RuleName;
import 'package:is_node_vocabulary/testing.dart' show fixtureEntryId;
import 'package:is_outcome_vocabulary/is_outcome_vocabulary.dart';
import 'package:is_share_point_file_connector/is_share_point_file_connector.dart';
import 'package:is_sign_in_vocabulary/is_sign_in_vocabulary.dart';
import 'package:is_tool_call_handler/is_tool_call_handler.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';
import 'package:test/test.dart';

import 'docx_fixture.dart' show docx, p, r;

/// Carries out each action as the airlock would under a rules table whose
/// one fetch row grants [grant] anywhere, beside [alsoRows]: a fetch no row
/// grants never runs, a granted one is answered with [response] as the
/// row's `keeps` lets it through, and any other action runs nothing. Keeps
/// each fetch it was asked for, and each it let through with the row that
/// granted it and the redirects it may follow.
final class _AirlockGranting implements CarriesOutActions {
  _AirlockGranting(
    GrantToFetch grant,
    this.response, {
    List<Rule> alsoRows = const [],
  }) : _rules = RulesVersion(
         fixtureEntryId('drive folder rules'),
         RulesTable.of(
           startingModel: ModelAndSignIn(
             signIn: ModelSignInName.parse('claude-team')!,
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

  @override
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
      GoesAsSignIn(fetch.signIn ?? fail('a fetch with no sign-in')),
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

/// A [code] refusal, in Graph's words [why].
WebResponse _refused(int code, String why) => UnsuccessfulResponse(
  ResponseStatus.parse(code)! as UnsuccessfulStatus,
  refusedBecause: why,
);

final _files = DriveFolder(
  drive: GraphId.parse('b!drive_1')!,
  folder: GraphId.parse('01FOLDER')!,
  signIn: SignIn.parse('cam-graph')!,
);

/// The folder [folder] on [_files]' drive, read as [signIn].
DriveFolder _filesIn(String folder, {String signIn = 'cam-graph'}) =>
    DriveFolder(
      drive: _files.drive,
      folder: GraphId.parse(folder)!,
      signIn: SignIn.parse(signIn)!,
    );

/// A world whose rules hold [grant], by default [_files]' listing grant.
_AirlockGranting _listingWorld(WebResponse response, {GrantToFetch? grant}) =>
    _AirlockGranting(grant ?? _files.listingGrant, response);

/// A world whose rules hold [grant], by default [_files]' file grant.
_AirlockGranting _fileWorld(
  WebResponse response, {
  GrantToFetch? grant,
  List<Rule> alsoRows = const [],
}) => _AirlockGranting(grant ?? _files.fileGrant, response, alsoRows: alsoRows);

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

final _teamSite = HttpsOrigin.parse('https://contoso.sharepoint.com')!;
final _oneDrive = HttpsOrigin.parse('https://contoso-my.sharepoint.com')!;

void main() {
  group('list_folder', () {
    const page =
        '{"value": [{"name": "Report.docx", "size": 2048, '
        '"lastModifiedDateTime": "2026-11-19T22:14:03Z", "file": {}}]}';

    test('fetches the folder\'s children as text, as the sign-in', () async {
      final world = _listingWorld(_ok(TextBody(page)));
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(reply.isError, isFalse);
      expect(
        reply.forModel,
        '- Report.docx (2 KB, changed 2026-11-19 22:14 UTC)',
      );
      final granted = world.sent.single;
      expect(granted.row.toString(), 'fetch-folder');
      expect(granted.redirects, isA<FollowsNoRedirect>());
      final request = granted.fetch;
      expect(request.origin.toString(), 'https://graph.microsoft.com');
      expect(
        request.path.value,
        r'/v1.0/drives/b!drive_1/items/01FOLDER/children'
        r'?$select=name,size,lastModifiedDateTime,folder',
      );
      expect(request.signIn?.name, 'cam-graph');
      expect(request.keep, BodyToKeep.text);
      expect(world.asked.single, request);
    });

    test('keeps only the shown fields, and says when Graph has more, '
        'never where', () async {
      const graphPage =
          '{"@odata.nextLink": "https://graph.microsoft.com/v1.0/next?token=s3",'
          ' "value": ['
          '{"name": "Minutes", "size": 0, '
          '"lastModifiedDateTime": "2026-11-20T09:00:00Z", '
          '"folder": {"childCount": 3, "view": {}}, "webUrl": "https://x"},'
          '{"name": "Report.docx", "size": 2048, '
          '"@microsoft.graph.downloadUrl": "https://dl", '
          '"lastModifiedDateTime": "2026-11-19T22:14:03Z", "file": {}}]}';
      final world = _listingWorld(_ok(const TextBody(graphPage)));
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(reply.isError, isFalse);
      expect(
        reply.forModel,
        '- Minutes/ (folder, changed 2026-11-20 09:00 UTC)\n'
        '- Report.docx (2 KB, changed 2026-11-19 22:14 UTC)\n'
        '(Graph has more items than these, which are not listed.)',
      );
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

    test('a name holding half a character is listed with U+FFFD in its '
        'place, beside the rest', () async {
      const graphPage =
          r'{"value": ['
          r'{"name": "a\ud83d.docx", "size": 2048, '
          r'"lastModifiedDateTime": "2026-11-20T09:00:00Z"},'
          r'{"name": "ok.docx", "size": 2048, '
          r'"lastModifiedDateTime": "2026-11-19T22:14:03Z"}]}';
      final world = _listingWorld(_ok(const TextBody(graphPage)));
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(
        (reply.isError, reply.forModel),
        (
          false,
          '- a�.docx (2 KB, changed 2026-11-20 09:00 UTC)\n'
              '- ok.docx (2 KB, changed 2026-11-19 22:14 UTC)',
        ),
      );
    });

    test('another folder\'s grant is never sent', () async {
      final world = _listingWorld(
        _ok(TextBody(page)),
        grant: _filesIn('01OTHER').listingGrant,
      );
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(reply.isError, isTrue);
      expect(world.sent, isEmpty);
    });

    test('a grant to another sign-in is never sent', () async {
      final world = _listingWorld(
        _ok(TextBody(page)),
        grant: _filesIn('01FOLDER', signIn: 'other-graph').listingGrant,
      );
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(reply.isError, isTrue);
      expect(world.sent, isEmpty);
    });

    test('a listing the driver did not keep is an error', () async {
      for (final notKept in [
        const BodyNotJson(),
        BodyDoesNotFitFields(JsonPath.top),
      ]) {
        final world = _listingWorld(_ok(notKept));
        final reply = await listFolder(_files).reply(JsonObject.of({}), world);
        expect(
          (reply.isError, reply.forModel),
          (
            true,
            "Graph's listing was not kept: it did not fit the grant's fields",
          ),
        );
      }
    });

    test('a refusal from Graph is an error, in its words', () async {
      final world = _listingWorld(_refused(403, 'accessDenied'));
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(
        (reply.isError, reply.forModel),
        (true, 'Graph answered 403: accessDenied'),
      );
    });

    test('a listing that is not Graph\'s shape is an error', () async {
      final world = _listingWorld(_ok(TextBody('{"nope": 1}')));
      final reply = await listFolder(_files).reply(JsonObject.of({}), world);
      expect(reply.isError, isTrue);
      expect(reply.forModel, contains('`value`'));
    });
  });

  group('read_docx', () {
    final handler = readDocx(_files, byDefault: 1000, atMost: 5000);
    final bytes = Uint8List.fromList(docx(p(r('Findings: none.'))));

    test('fetches the file by name as bytes and reads its text', () async {
      final world = _fileWorld(_ok(BytesBody(bytes)));
      final reply = await handler.reply(
        JsonObject.of({'name': 'Incident report #2.docx'}),
        world,
      );
      expect(reply.isError, isFalse);
      expect(
        reply.forModel,
        'Findings: none.\n\n'
        '[The whole of Incident report #2.docx, 15 characters.]',
      );
      final granted = world.sent.single;
      expect(granted.row.toString(), 'fetch-folder');
      expect(granted.redirects, isA<FollowsNoRedirect>());
      final request = granted.fetch;
      expect(
        request.path.value,
        '/v1.0/drives/b!drive_1/items/01FOLDER:/'
        'Incident%20report%20%232.docx:/content',
      );
      expect(request.keep, BodyToKeep.bytes);
    });

    test("a mission's redirect row lets the read follow Graph's one hop to "
        'the team site or OneDrive', () async {
      final world = _fileWorld(
        _ok(BytesBody(bytes)),
        alsoRows: [
          MayFollowRedirect(
            name: RuleName.parse('graph-downloads')!,
            where: const Anywhere(),
            to: RedirectsTo.of([_teamSite, _oneDrive])!,
          ),
        ],
      );
      final reply = await handler.reply(
        JsonObject.of({'name': 'Report.docx'}),
        world,
      );
      expect(reply.isError, isFalse);
      final granted = world.sent.single;
      expect(granted.row.toString(), 'fetch-folder');
      expect(
        granted.redirects,
        isA<RedirectsTo>().having(
          (rule) => rule.sites,
          'sites',
          unorderedEquals([_teamSite, _oneDrive]),
        ),
      );
    });

    test('a redirect the rules did not follow says where it led', () async {
      final world = _fileWorld(
        RedirectNotFollowedResponse(
          ResponseStatus.parse(302)! as RedirectStatus,
          HopRefused(WhyHopRefused.noRedirectGranted, to: _teamSite.origin),
        ),
      );
      final reply = await handler.reply(
        JsonObject.of({'name': 'Report.docx'}),
        world,
      );
      expect(reply.isError, isTrue);
      expect(
        reply.forModel,
        'Graph answered 302, a redirect to https://contoso.sharepoint.com '
        'that was not followed (noRedirectGranted)',
      );
    });

    test('another folder\'s grant never sends a read', () async {
      final world = _fileWorld(
        _ok(BytesBody(bytes)),
        grant: _filesIn('01OTHER').fileGrant,
      );
      final reply = await handler.reply(
        JsonObject.of({'name': 'Report.docx'}),
        world,
      );
      expect(reply.isError, isTrue);
      expect(world.sent, isEmpty);
    });

    test('a name with a `/` is refused before it is fetched', () async {
      final world = _fileWorld(_ok(BytesBody(bytes)));
      final reply = await handler.reply(
        JsonObject.of({'name': 'sub/Report.docx'}),
        world,
      );
      expect(reply.isError, isTrue);
      expect(world.asked, isEmpty);
    });

    test(
      'text where bytes were asked for is an error, not a document',
      () async {
        final world = _fileWorld(_ok(TextBody('<html>')));
        final reply = await handler.reply(
          JsonObject.of({'name': 'a.docx'}),
          world,
        );
        expect(
          (reply.isError, reply.forModel),
          (true, 'Graph sent text for a.docx, not its bytes'),
        );
      },
    );

    test('a missing file is Graph\'s 404, as an error', () async {
      final world = _fileWorld(_refused(404, 'itemNotFound'));
      final reply = await handler.reply(
        JsonObject.of({'name': 'gone.docx'}),
        world,
      );
      expect(reply.forModel, 'Graph answered 404: itemNotFound');
    });

    test('bytes that are not a .docx say why', () async {
      final world = _fileWorld(_ok(BytesBody(Uint8List.fromList([1, 2]))));
      final reply = await handler.reply(
        JsonObject.of({'name': 'odd.docx'}),
        world,
      );
      expect(reply.isError, isTrue);
      expect(reply.forModel, startsWith('odd.docx could not be read: '));
    });

    test('anything but a .docx is refused before it is fetched', () async {
      final world = _fileWorld(_ok(const NoBody()));
      final reply = await handler.reply(
        JsonObject.of({'name': 'scan.pdf'}),
        world,
      );
      expect(reply.isError, isTrue);
      expect(world.sent, isEmpty);
      expect(world.asked, isEmpty);
    });

    test('a name with `..` is refused before it is fetched', () async {
      final world = _fileWorld(_ok(const NoBody()));
      final reply = await handler.reply(
        JsonObject.of({'name': 'v1..2.docx'}),
        world,
      );
      expect(reply.isError, isTrue);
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
              'signIn': 'cam-graph',
              'keep': 'text',
            },
          },
        },
      ]);
    });

    test('proposes the fetch the Dart handler sends', () async {
      final world = _listingWorld(_ok(const TextBody('{"value": []}')));
      await listFolder(_files).reply(JsonObject.of({}), world);
      expect(
        jsonEncode(fetch.toJson()),
        jsonEncode(world.sent.single.fetch.toJson()),
      );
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
      expect(fetch.signIn, _files.signIn);
      expect(reaches(_files.listingGrant, fetch.path), isTrue);
      expect(reaches(_filesIn('01OTHER').listingGrant, fetch.path), isFalse);
    });

    test('its grant reaches no file in the folder', () {
      final file = WebPath.parse(
        '/v1.0/drives/b!drive_1/items/01FOLDER:/Report.docx:/content',
      )!;
      expect(reaches(_files.fileGrant, file), isTrue);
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

    test('fileGrant spells one file by name on the wire, keeping its body '
        'whole, read back the same', () {
      final grant = _files.fileGrant;
      final json = JsonObject.decode(jsonEncode(grant.toJson()));
      expect(json.raw('from'), {
        'kind': 'pathsMatching',
        'origin': 'https://graph.microsoft.com',
        'patterns': [
          {
            'path': '/v1.0/drives/b!drive_1/items/01FOLDER:/{name}:/content',
            'queryOptions': <Object?>[],
          },
        ],
      });
      expect(json.raw('keeps'), {'rule': 'wholeBody'});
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
