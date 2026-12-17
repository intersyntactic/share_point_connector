import 'package:is_action_vocabulary/is_action_vocabulary.dart'
    show ActionCase, FetchAction;
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_tool_call_handler/is_tool_call_handler.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_tool_expression_vocabulary/is_tool_expression_vocabulary.dart'
    show
        Expression,
        ListValue,
        Literal,
        LiteralValue,
        RecordKey,
        RecordOf,
        RecordValue,
        Value;
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';

import 'folder_tools.dart';
import 'folder_listing.dart';

/// A Microsoft Graph id: a drive's (`b!…`) or a drive item's (`01…`).
/// Only letters, digits, `!`, `-` and `_`, so it can sit in a path whole.
final class GraphId {
  const GraphId._(this.value);

  /// [raw] as a Graph id, or null when it holds anything else.
  static GraphId? parse(String raw) =>
      _graphId.hasMatch(raw) ? GraphId._(raw) : null;

  final String value;

  @override
  bool operator ==(Object other) => other is GraphId && other.value == value;

  @override
  int get hashCode => value.hashCode;

  @override
  String toString() => value;
}

final _graphId = RegExp(r'^[A-Za-z0-9!_-]+$');

/// One folder in a SharePoint or OneDrive drive, named by its Graph ids as
/// configured, and read as [account].
final class DriveFolder {
  const DriveFolder({
    required this.drive,
    required this.folder,
    required this.account,
  });

  final GraphId drive;
  final GraphId folder;
  final Account account;

  /// The grant [listFolder] and [listingTool] need and nothing more: the
  /// folder's listing with a `$select` of the shown fields, as [account],
  /// keeping only [_keptListing] and whether Graph has more pages.
  GrantToFetch get listingGrant => GrantToFetch(
    FromPathsMatching.of(_graph, [_listingPattern])!,
    GoesAsAccount(account),
    keeps: KeepsJsonFields(_keptListing, keepsWhetherMorePages: true),
  );

  /// The grant [readDocx] needs: a file in the folder by name, as [account],
  /// its body kept whole as the fetch asks.
  GrantToFetch get fileGrant => GrantToFetch(
    FromPathsMatching.of(_graph, [PathPattern.parse(_filePath('{name}'))!])!,
    GoesAsAccount(account),
    keeps: const KeepsWholeBody(),
  );

  /// `list_folder` as a tool sent as data: one proposal of the airlock's
  /// `fetch` action for the folder's listing as [account], whose JSON the
  /// model reads as [listingGrant] keeps it. Its path is one [listingGrant]
  /// matches.
  OneActionTool get listingTool => OneActionTool.of(
    name: listFolderName,
    description:
        "Lists what is in this folder's files, as Microsoft Graph's JSON: "
        "each item's name, size, when it was last changed, and `folder` "
        'when it is a folder. Returns the first page only. `@morePages` is '
        'true when the folder has more items than shown.',
    input: Input.none,
    action: ActionName.parse(ActionCase.fetch.wire)!,
    actionInput: _fetchInput(_listingFetch),
  );

  WebFetch get _listingFetch => WebFetch(
    _graph,
    path: _listingRequest,
    account: account,
    keep: BodyToKeep.text,
  );

  String get _folderPath => '/v1.0/drives/$drive/items/$folder';

  String get _listingPath => '$_folderPath/children';

  /// The listing, which must name the fields it returns, and only from
  /// [_shownFields].
  PathPattern get _listingPattern => PathPattern.parse(
    _listingPath,
    queryOptions: {
      _select: QueryOptionRule.of(QueryOptionPresence.mustCarry, _shownFields)!,
    },
  )!;

  /// The listing with only [_shownFields].
  WebPath get _listingRequest => WebPath.parse(
    '$_listingPath?${_select.value}=${_shownFields.join(',')}',
  )!;

  /// The file named by [segment], one path segment, already encoded.
  String _filePath(String segment) => '$_folderPath:/$segment:/content';
}

final _graph = Origin.parse('https://graph.microsoft.com')!;

/// [fetch] as the expression whose answer is the `fetch` action's input,
/// each field spelled by its own vocabulary's wire encoder.
Expression _fetchInput(WebFetch fetch) => RecordOf(
  entries: {
    RecordKey.of('origin'): _literal(encodeOrigin(fetch.origin)),
    RecordKey.of('path'): _literal(encodeWebPath(fetch.path)),
    if (fetch.account case final account?)
      RecordKey.of('account'): _literal(encodeAccount(account)),
    RecordKey.of('keep'): _literal(encodeBodyToKeep(fetch.keep)),
  },
);

/// [json], one of the strings a wire encoder writes, as a literal.
Expression _literal(Object? json) => switch (Value.fromJson(
  JsonValue.parse(json),
)) {
  final LiteralValue value => Literal(value),
  ListValue() || RecordValue() => throw StateError('$json is not a literal'),
};

final _select = QueryOptionName.parse(r'$select')!;

/// The fields of a listing the model is shown. Without a `$select`, Graph
/// adds each file's `@microsoft.graph.downloadUrl` and
/// `@microsoft.graph.downloadUrlNoAuth`: links anyone holding them can
/// download the file from, signed in or not.
const _shownFields = ['name', 'size', 'lastModifiedDateTime', 'folder'];

/// What of a listing reaches the model: under `value`, each item's
/// [_shownFields], with only `childCount` of a folder's `folder` facet.
final _keptListing = _fields({
  'value': _fields({
    'name': const KeptScalar(),
    'size': const KeptScalar(),
    'lastModifiedDateTime': const KeptScalar(),
    'folder': _fields({'childCount': const KeptScalar()}),
  }),
});

/// [fields], each name one a [JsonFieldName] can hold, as fields to keep.
JsonFieldsToKeep _fields(Map<String, KeptJsonValue> fields) =>
    JsonFieldsToKeep.of({
      for (final MapEntry(:key, :value) in fields.entries)
        JsonFieldName.parse(key)!: value,
    })!;

/// `list_folder` over [files].
ToolHandler<(), FolderListing> listFolder(DriveFolder files) =>
    listFolderSpec.handledBy(
      (_) => NeedsAction.outputOf(
        FetchAction(files._listingFetch),
        then: (WebResponse response) => _fromBody(
          response,
          (body) => switch (body) {
            TextBody(:final text) => _listing(text),
            NoBody() => const Failed('Graph sent a listing with no body'),
            BytesBody() => const Failed('Graph sent bytes for a listing'),
            BodyNotKept() => const Failed(
              "Graph's listing was not kept: it did not fit the grant's fields",
            ),
            BodyTooLargeToRecord() => const Failed(
              "Graph's listing was too large to record",
            ),
          },
        ),
      ),
    );

/// The listing [json] holds. Half a surrogate pair or a noncharacter in a
/// file's name becomes U+FFFD, so one such name doesn't hide the folder.
Result<FolderListing> _listing(String json) {
  try {
    return Done(
      FolderListing.fromGraph(
        JsonObject.decodeReplacingNonInterchangeCharacters(json),
      ),
    );
  } on FormatException catch (e) {
    return Failed("Graph's listing could not be read: ${e.message}");
  }
}

/// `read_docx` over [files], its `maxChars` [byDefault] and [atMost].
ToolHandler<ReadDocxCall, DocxPassage> readDocx(
  DriveFolder files, {
  int byDefault = readDocxByDefault,
  int atMost = readDocxAtMost,
}) => readDocxSpec(byDefault: byDefault, atMost: atMost).handledBy((call) {
  if (!call.name.value.toLowerCase().endsWith('.docx')) {
    return Failed(
      '${call.name} is not a Word document (.docx), the one '
      'kind read so far',
    );
  }
  final path = WebPath.parse(
    files._filePath(Uri.encodeComponent(call.name.value)),
  );
  if (path == null) {
    return Failed('${call.name} has `..` in it, which no path may carry');
  }
  return NeedsAction.outputOf(
    FetchAction(
      WebFetch(
        _graph,
        path: path,
        account: files.account,
        keep: BodyToKeep.bytes,
      ),
    ),
    then: (WebResponse response) => _fromBody(
      response,
      (body) => switch (body) {
        BytesBody(:final bytes) => _passage(call, bytes),
        NoBody() => Failed('Graph sent ${call.name} with no body'),
        TextBody() => Failed('Graph sent text for ${call.name}, not its bytes'),
        BodyNotKept() => Failed(
          '${call.name} was not kept: the grant keeps only JSON fields',
        ),
        BodyTooLargeToRecord() => Failed(
          '${call.name} is too large to record, so it was not read',
        ),
      },
    ),
  );
});

Result<DocxPassage> _passage(ReadDocxCall call, List<int> bytes) {
  try {
    return Done(DocxPassage.read(call, bytes));
  } on FormatException catch (e) {
    return Failed('${call.name} could not be read: ${e.message}');
  }
}

/// What [read] makes of a 2xx answer's body, or why Graph's answer has none:
/// a redirect the airlock's rules didn't follow, or Graph's refusal in its
/// own words when it gave them.
Result<T> _fromBody<T>(
  WebResponse response,
  Result<T> Function(ResponseBody body) read,
) => switch (response) {
  SuccessfulResponse(:final body) => read(body),
  RedirectNotFollowedResponse(:final status, :final notFollowed) => Failed(
    'Graph answered $status, a redirect ${switch (notFollowed) {
      HopRefused(:final to, :final why) => 'to $to that was not followed (${why.name})',
      NoHop(:final why) => 'that could not be followed (${why.name})',
    }}',
  ),
  UnsuccessfulResponse(:final status, refusedBecause: final why?) => Failed(
    'Graph answered $status: $why',
  ),
  UnsuccessfulResponse(:final status) => Failed(
    'Graph answered $status, with no body',
  ),
};
