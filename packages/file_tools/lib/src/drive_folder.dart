import 'package:is_action_vocabulary/is_action_vocabulary.dart' show ActionCase;
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_tool_expression_vocabulary/is_tool_expression_vocabulary.dart'
    show
        Expression,
        ListOf,
        ListValue,
        Literal,
        LiteralValue,
        ParameterName,
        ParameterReference,
        RecordKey,
        RecordOf,
        RecordValue,
        Value;
import 'package:is_web_address_vocabulary/is_web_address_vocabulary.dart';
import 'package:is_web_request_vocabulary/is_web_request_vocabulary.dart';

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
/// configured, read and written as [account], whose files Graph serves
/// from [filesServedFrom].
final class DriveFolder {
  const DriveFolder({
    required this.drive,
    required this.folder,
    required this.account,
    required this.filesServedFrom,
  });

  final GraphId drive;
  final GraphId folder;
  final Account account;

  /// The site Graph redirects a file's download to: the tenant's
  /// `https://<tenant>.sharepoint.com`, or `-my.sharepoint.com` for a
  /// OneDrive.
  final HttpsOrigin filesServedFrom;

  /// The grant [listingTool] needs and nothing more: the
  /// folder's listing with a `$select` of the shown fields, as [account],
  /// keeping only [_keptListing] and whether Graph has more pages.
  GrantToFetch get listingGrant => GrantToFetch(
    FromPathsMatching.of(_graph, [_listingPattern])!,
    GoesAsAccount(account),
    keeps: KeepsJsonFields(_keptListing, keepsWhetherMorePages: true),
  );

  /// `list_folder` as a tool sent as data: one proposal of the airlock's
  /// `fetch` action for the folder's listing as [account], whose JSON the
  /// model reads as [listingGrant] keeps it. Its path is one [listingGrant]
  /// matches.
  OneActionTool get listingTool => OneActionTool.of(
    name: ToolName.of('list_folder'),
    description:
        "Lists what is in this folder's files, as Microsoft Graph's JSON: "
        "each item's name, size, when it was last changed, and `folder` "
        'when it is a folder. Returns the first page only. `@morePages` is '
        'true when the folder has more items than shown.',
    input: Input.none,
    action: ActionName.parse(ActionCase.fetch.wire)!,
    actionInput: _fetchInput(_listingFetch),
  );

  /// The grant [fetchFileTool] needs: a [kind] file in the folder by name,
  /// as [account], saved by the web request driver to a file named by its
  /// sha256, of at most [mostBytes]. Its `keeps` is a JSON field no such
  /// file has: a save keeps nothing of the body, and flight rules refuse a
  /// plain fetch this row covers, so this keeps nothing even if one got by.
  GrantToFetch fileFetchGrant(FileKind kind, {int mostBytes = fileAtMost}) =>
      GrantToFetch(
        FromPathsMatching.of(_graph, [PathPattern.parse(_filePath(kind))!])!,
        GoesAsAccount(account),
        keeps: KeepsJsonFields(_keptOfNoFile, keepsWhetherMorePages: false),
        savesToFile: SavesBodyToFile.upTo(mostBytes)!,
      );

  /// The redirect [fileFetchGrant]'s fetches need: Graph answers a file's
  /// `content` with a 302 to a signed download on [filesServedFrom], which
  /// is fetched once, with no account. A row of it isn't tied to
  /// [fileFetchGrant]: flight rules lend its site to every fetch row
  /// covering the same trajectory that follows no redirect of its own.
  RedirectsTo get fileRedirect => RedirectsTo.of([filesServedFrom])!;

  /// `fetch_file` as a tool sent as data: one `fetch` of a [kind] file in
  /// the folder, by name, as [account], whose body the web request driver
  /// saves to a file the model never reads. The model gives the name
  /// without the extension, which the path adds, so only a [kind] file can
  /// be addressed. Its path is one [fileFetchGrant] matches.
  OneActionTool fetchFileTool(FileKind kind) => OneActionTool.of(
    name: ToolName.of('fetch_file'),
    description:
        "Fetches a ${kind.described} from this folder's files and keeps it "
        'for other tools to read: it answers with the kept file\'s sha256, '
        'its size in bytes and its type, never its contents. Give the sha256 '
        'to a tool that reads ${kind.described}s. Give the name as '
        'list_folder shows it but without ".${kind.extension}": for "Site '
        'report.${kind.extension}", give "Site report".',
    input: Input.field(_nameField(kind)),
    action: ActionName.parse(ActionCase.fetch.wire)!,
    actionInput: RecordOf(
      entries: {
        RecordKey.of('origin'): _literal(encodeOrigin(_graph)),
        RecordKey.of('path'): _filledPath(_filePath(kind)),
        RecordKey.of('account'): _literal(encodeAccount(account)),
        RecordKey.of('keep'): _literal(encodeBodyToKeep(BodyToKeep.none)),
        RecordKey.of('keepTo'): _literal(encodeFileByHash(const FileByHash())),
      },
    ),
  );

  /// The grant [putFileTool] needs: a PUT of a built file of at most
  /// [mostBytes] to a new [kind] file in the folder, by name, as [account],
  /// which Graph refuses where a file of that name already is. Only the
  /// new file's name, size and link come back: Graph's answer also carries
  /// a download link that needs no sign-in.
  GrantToCreateFromBuiltFile fileCreateGrant(
    FileKind kind, {
    int mostBytes = fileAtMost,
  }) => GrantToCreateFromBuiltFile.of(
    origin: _graph,
    patterns: [PathPattern.parse(_filePath(kind))!],
    account: account,
    sendsBuiltFile: SendsBuiltFile.upTo(mostBytes)!,
    keeps: KeepsJsonFields(_keptOfCreated),
    refusesOverwriteBy: _refusesOverwrite,
  )!;

  /// `put_file` as a tool sent as data: one PUT, as [account], of a file a
  /// program built, named by its sha256, to a new [kind] file in the
  /// folder. The path carries Graph's create-only option, so a file of that
  /// name is never replaced. The body names a built file, never a fetched
  /// one, so a fetched file can't be sent. Its path is one
  /// [fileCreateGrant] matches.
  OneActionTool putFileTool(FileKind kind) => OneActionTool.of(
    name: ToolName.of('put_file'),
    description:
        "Saves a ${kind.described} a tool built into this folder's files, "
        'as a new file: give the sha256 the building tool answered with, '
        'and the name without ".${kind.extension}". It never replaces a '
        'file: if one of that name is already there, it is refused, so '
        'choose another name. It answers with the new file\'s name, size '
        'and link.',
    input: Input.fields2(
      Field(
        const VouchedText.constant('sha256'),
        Schema.string(
          minLength: const VouchedNumber.constant(64),
          maxLength: const VouchedNumber.constant(64),
        ),
        description:
            'The built file\'s sha256, in lower-case hex, as the tool that '
            'built it answered.',
      ),
      _nameField(kind),
      (String sha256, String name) => (),
    ),
    action: ActionName.parse(ActionCase.makeWebRequests.wire)!,
    actionInput: ListOf(
      items: [
        RecordOf(
          entries: {
            RecordKey.of('origin'): _literal(encodeOrigin(_graph)),
            RecordKey.of('method'): _literal(encodeMethod(Method.put)),
            RecordKey.of('path'): _filledPath(
              '${_filePath(kind)}?$_createOnlyQuery',
            ),
            RecordKey.of('account'): _literal(encodeAccount(account)),
            RecordKey.of('body'): RecordOf(
              entries: {
                RecordKey.of('builtFile'): _parameter('sha256'),
                RecordKey.of('contentType'): _literal(
                  encodeContentType(kind.contentType),
                ),
              },
            ),
            RecordKey.of('keep'): _literal(encodeBodyToKeep(BodyToKeep.text)),
          },
        ),
      ],
    ),
  );

  /// A [kind] file in the folder, `{name}.<extension>`, as both the tools'
  /// path template and the grants' pattern, so the two can't drift.
  String _filePath(FileKind kind) =>
      '$_folderPath:/{name}.${kind.extension}:/content';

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

/// [name], one of the tool's own fields, as a reference to the call's value.
Expression _parameter(String name) =>
    ParameterReference(parameter: ParameterName.of(name));

/// The `name` field of a tool addressing a [kind] file: its name without
/// the extension, which the path adds.
Field<String> _nameField(FileKind kind) => Field(
  const VouchedText.constant('name'),
  Schema.string(
    minLength: const VouchedNumber.constant(1),
    maxLength: const VouchedNumber.constant(250),
  ),
  description:
      'The file\'s name as list_folder shows it, without '
      '".${kind.extension}".',
);

/// [template] filled with the tool's `name`, as a path a web request
/// reads: each fill is one segment, encoded there.
Expression _filledPath(String template) => RecordOf(
  entries: {
    RecordKey.of('template'): _literal(template),
    RecordKey.of('fills'): RecordOf(
      entries: {RecordKey.of('name'): _parameter('name')},
    ),
  },
);

/// A kind of file the folder's tools fetch and put, each pinned to its
/// extension in the tools' paths and the grants' patterns.
enum FileKind {
  wordDocument(
    'docx',
    'Word document',
    'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  );

  const FileKind(this.extension, this.described, this._contentType);

  /// The extension, without its dot.
  final String extension;

  /// What the model is told the file is.
  final String described;

  final String _contentType;

  ContentType get contentType => ContentType.parse(_contentType)!;
}

/// The most bytes `fetch_file` saves and `put_file` sends by default.
const fileAtMost = 8 * 1024 * 1024;

/// What a fetch that saves no file keeps under [DriveFolder.fileFetchGrant]:
/// one field no file the tools address has, since none is JSON.
final _keptOfNoFile = _fields({'savedToFileOnly': const KeptScalar()});

/// What of Graph's answer to a PUT reaches the model. Graph also sends
/// `@microsoft.graph.downloadUrl`, which anyone holding it can download
/// the file from.
final _keptOfCreated = _fields({
  'name': const KeptScalar(),
  'size': const KeptScalar(),
  'webUrl': const KeptScalar(),
});

final _conflictBehavior = QueryOptionName.parse(
  '@microsoft.graph.conflictBehavior',
)!;

/// Graph's word for refusing a write where a file already is.
const _refuseWord = 'fail';

final _refusesOverwrite = RefusesOverwriteBy.of(
  _conflictBehavior,
  _refuseWord,
)!;

/// [_refusesOverwrite] as `put_file`'s query, spelled as the grant's pin
/// matches it.
const _createOnlyQuery = '%40microsoft.graph.conflictBehavior=$_refuseWord';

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
