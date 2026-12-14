import 'package:is_airlock_api/is_airlock_api.dart';
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_sign_in_vocabulary/is_sign_in_vocabulary.dart';
import 'package:is_tool/is_tool.dart';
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
/// configured, and read as [signIn].
final class DriveFolder {
  const DriveFolder({
    required this.drive,
    required this.folder,
    required this.signIn,
  });

  final GraphId drive;
  final GraphId folder;
  final SignIn signIn;

  /// The grant the rules give both tools: the folder's listing with a
  /// `$select` of the shown fields, and a file in it by name, as [signIn].
  /// Built from the same paths the tools fetch, for whoever writes the rules.
  GrantToFetch get grantToFetch => GrantToFetch(
    FromPathsMatching.of(_graph, [
      _listingPattern,
      PathPattern.parse(_filePath('{name}'))!,
    ])!,
    GoesAsSignIn(signIn),
  );

  /// The grant [listingTool] needs and nothing more: the folder's listing,
  /// as [signIn], and no file in it.
  GrantToFetch get listingGrant => GrantToFetch(
    FromPathsMatching.of(_graph, [_listingPattern])!,
    GoesAsSignIn(signIn),
  );

  /// `list_folder` as a tool sent as data: one proposal of the airlock's
  /// `fetch` program for the folder's listing as [signIn], whose JSON the
  /// model reads as Graph sent it. Its path is one [listingGrant] matches.
  OneActionTool get listingTool => OneActionTool.of(
    name: listFolderName,
    description:
        "Lists what is in this folder's files, as Microsoft Graph's JSON: "
        "each item's name, size, when it was last changed, and `folder` "
        'when it is a folder. Returns the first page only. If the result '
        'contains @odata.nextLink, the folder has more items than shown.',
    input: Input.none,
    program: AirlockProgramName.parse(Program.fetch.name)!,
    programInput: _fetchInput(_listingFetch),
  );

  WebFetch get _listingFetch => WebFetch(
    _graph,
    path: _listingRequest,
    signIn: signIn,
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

/// [fetch] as the expression whose answer is the `fetch` program's input,
/// each field spelled by its own vocabulary's wire encoder.
Expression _fetchInput(WebFetch fetch) => RecordOf(
  entries: {
    RecordKey.of('origin'): _literal(encodeOrigin(fetch.origin)),
    RecordKey.of('path'): _literal(encodeWebPath(fetch.path)),
    if (fetch.signIn case final signIn?)
      RecordKey.of('signIn'): _literal(encodeSignIn(signIn)),
    RecordKey.of('keep'): _literal(encodeBodyToKeep(fetch.keep)),
  },
);

/// [json], one of the strings a wire encoder writes, as a literal.
Expression _literal(Object? json) => switch (Value.fromJson(json)) {
  final LiteralValue value => Literal(value),
  ListValue() || RecordValue() => throw StateError('$json is not a literal'),
};

final _select = QueryOptionName.parse(r'$select')!;

/// The fields of a listing the model is shown. Without a `$select`, Graph
/// adds each file's `@microsoft.graph.downloadUrl` and
/// `@microsoft.graph.downloadUrlNoAuth`: links anyone holding them can
/// download the file from, signed in or not.
const _shownFields = ['name', 'size', 'lastModifiedDateTime', 'folder'];

/// `list_folder` over [files].
ToolHandler<(), FolderListing> listFolder(DriveFolder files) =>
    listFolderSpec.handledBy(
      (_) => Program.fetch.runOrFail(
        files._listingFetch,
        then: (response) => _fromBody(
          response,
          (body) => switch (body) {
            TextBody(:final text) => _listing(text),
            NoBody() => const Failed('Graph sent a listing with no body'),
            BytesBody() => const Failed('Graph sent bytes for a listing'),
            BodyNotKept() => const Failed(
              "Graph's listing was not kept: it did not fit the grant's fields",
            ),
          },
        ),
      ),
    );

Result<FolderListing> _listing(String json) {
  try {
    return Done(FolderListing.fromGraph(JsonObject.decode(json)));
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
  return Program.fetch.runOrFail(
    WebFetch(_graph, path: path, signIn: files.signIn, keep: BodyToKeep.bytes),
    then: (response) => _fromBody(
      response,
      (body) => switch (body) {
        BytesBody(:final bytes) => _passage(call, bytes),
        NoBody() => Failed('Graph sent ${call.name} with no body'),
        TextBody() => Failed('Graph sent text for ${call.name}, not its bytes'),
        BodyNotKept() => Failed(
          '${call.name} was not kept: the grant keeps only JSON fields',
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
