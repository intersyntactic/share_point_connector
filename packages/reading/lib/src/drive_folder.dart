import 'package:is_action_vocabulary/is_action_vocabulary.dart' show ActionCase;
import 'package:is_flight_rules/is_flight_rules.dart';
import 'package:is_account_vocabulary/is_account_vocabulary.dart';
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';
import 'package:is_tool_expression_vocabulary/is_tool_expression_vocabulary.dart'
    show
        Expression,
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

  /// `read_docx` as a tool sent as data: one `fetch` of a Word document
  /// in the folder, by name, as [account], keeping only a window of its
  /// text, which the web request driver has the reader of [reader] cut.
  /// The model gives the name without `.docx`, which the path adds, so only
  /// a Word document can be addressed. `maxChars` is [byDefault] unasked and
  /// [atMost] at most, both shown in the schema. Its path is one
  /// [wordTextGrant] matches.
  OneActionTool readDocxTool({
    required DocxModuleVersion reader,
    int byDefault = readDocxByDefault,
    int atMost = readDocxAtMost,
  }) => OneActionTool.of(
    name: ToolName.of('read_docx'),
    description:
        "Reads a Word document in this folder's files as text, in light "
        'Markdown: at most maxChars characters from offset, with the '
        "document's length in characters and its fingerprint. To read on, "
        'call again with a later offset. If a later read gives a different '
        'fingerprint, the document has changed since: start again from '
        'offset 0. When you answer from only part of a document, tell '
        'the user how far you read. Give the name as list_folder shows it '
        'but without ".docx": for "Site report.docx", give "Site report". '
        'It keeps headings, lists, tables, footnotes and text boxes. A part '
        'it cannot show as words is marked where it sits, such as a comment, '
        'an equation, a chart, an image or a tracked change. Their content '
        'is not included, and a header or footer is not read, so say so '
        'when an answer might depend on one. '
        r'A backslash before an ASCII punctuation character, as in \# or \[, '
        r"marks that character as the document's own text rather than Markdown "
        r"or one of the reader's markers, so \\ is one backslash; any other "
        r"backslash is just a backslash, and escaping doesn't make **, __, a "
        r'backtick or [text](link) writable.',
    input: Input.fields3(
      Field(
        const VouchedText.constant('name'),
        Schema.string(
          minLength: const VouchedNumber.constant(1),
          maxLength: const VouchedNumber.constant(250),
        ),
        description:
            'The document\'s name as list_folder shows it, without '
            '".docx".',
      ),
      Field.orDefault(
        const VouchedText.constant('offset'),
        Schema.integer(minimum: const VouchedNumber.constant(0)),
        0,
        description: 'Where in the text to start, in characters.',
      ),
      Field.orDefault(
        const VouchedText.constant('maxChars'),
        Schema.integer(
          minimum: const VouchedNumber.constant(1),
          maximum: _hostWrote(atMost),
        ),
        byDefault,
        description: 'The most characters to read.',
      ),
      (String name, int offset, int maxChars) => (),
    ),
    action: ActionName.parse(ActionCase.fetch.wire)!,
    actionInput: RecordOf(
      entries: {
        RecordKey.of('origin'): _literal(encodeOrigin(_graph)),
        RecordKey.of('path'): RecordOf(
          entries: {
            RecordKey.of('template'): _literal(_documentPath),
            RecordKey.of('fills'): RecordOf(
              entries: {RecordKey.of('name'): _parameter('name')},
            ),
          },
        ),
        RecordKey.of('account'): _literal(encodeAccount(account)),
        RecordKey.of('keep'): _literal(encodeBodyToKeep(BodyToKeep.none)),
        RecordKey.of('readAs'): RecordOf(
          entries: {
            RecordKey.of('offset'): _parameter('offset'),
            RecordKey.of('maxChars'): _parameter('maxChars'),
            RecordKey.of('readerVersion'): _literal(reader.value),
          },
        ),
      },
    ),
  );

  /// The grant [readDocxTool] needs: a Word document in the folder by name,
  /// as [account], keeping a window of at most [atMost] characters of its
  /// text, cut by the reader of [reader]. Its `keeps`, which a fetch that
  /// reads no text would get, is a JSON field no Word document has, so such
  /// a fetch keeps nothing: a fetch for bytes is refused, and one for text
  /// gets a zip, which isn't text.
  GrantToFetch wordTextGrant({
    required DocxModuleVersion reader,
    int atMost = readDocxAtMost,
  }) => GrantToFetch(
    FromPathsMatching.of(_graph, [PathPattern.parse(_documentPath)!])!,
    GoesAsAccount(account),
    keeps: KeepsJsonFields(_keptOfNoDocument, keepsWhetherMorePages: false),
    readsWordText: ReadsWordText.upTo(atMost, readerVersion: reader)!,
  );

  /// A Word document in the folder, `{name}.docx`, as both [readDocxTool]'s
  /// path template and [wordTextGrant]'s pattern, so the two can't drift.
  String get _documentPath => '$_folderPath:/{name}.docx:/content';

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

/// [bound], which whoever hosts the tool set, as a bound a refusal may
/// repeat: the model wrote none of it.
VouchedNumber _hostWrote(int bound) =>
    VouchedJsonValue.notWrittenBySender(JsonValue.parse(bound))
        .asVouchedInteger();

/// How many characters `read_docx` reads when the model doesn't say:
/// about 5,000 tokens, a few pages of a report.
const readDocxByDefault = 20000;

/// The most characters one `read_docx` call may ask for.
const readDocxAtMost = 100000;

/// What a fetch that reads no Word text keeps under [DriveFolder.wordTextGrant]:
/// one field no Word document has, since a .docx is a zip and never JSON.
final _keptOfNoDocument = _fields({'wordTextOnly': const KeptScalar()});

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
