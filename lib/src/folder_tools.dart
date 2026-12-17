import 'package:is_docx_module/is_docx_module.dart'
    show TextWindow, WordDocument;
import 'package:checked_json/checked_json.dart' show WantedPhrase;
import 'package:is_tool_definition_vocabulary/is_tool_definition_vocabulary.dart';

import 'folder_listing.dart';
import 'name_in_folder.dart';

/// The name of the tool that lists the folder, whichever way it is sent.
final listFolderName = ToolName.of('list_folder');

/// `list_folder`: what the folder a host gave the tool holds. Takes
/// nothing; the folder is the host's, never the model's to name.
final listFolderSpec = ToolSpec<(), FolderListing>(
  name: listFolderName,
  description:
      "Lists the documents in this folder's files: each one's name, size "
      'and when it was last changed, newest first.',
  input: Input.none,
  output: Output((listing) => listing.forModel),
);

/// Where a tool call's input begins: always the root of its own object. An
/// [Input]'s builder is handed values with no path, so a refusal of a
/// value's content is placed from here.
final _callInput = JsonObject.of(const {}).path;

/// A call to `read_docx`: which document, and the part of its text.
final class ReadDocxCall {
  const ReadDocxCall(this.name, {required this.offset, required this.maxChars});

  final NameInFolder name;
  final int offset;
  final int maxChars;
}

/// How many characters `read_docx` reads when the model doesn't say:
/// about 5,000 tokens, a few pages of a report.
const readDocxByDefault = 20000;

/// The most characters one `read_docx` call may ask for.
const readDocxAtMost = 100000;

/// `read_docx`, its `maxChars` [byDefault] and [atMost]: how much of a
/// report reaches the model unasked, and in one call. Throws an
/// [ArgumentError] unless 1 <= [byDefault] <= [atMost].
ToolSpec<ReadDocxCall, DocxPassage> readDocxSpec({
  int byDefault = readDocxByDefault,
  int atMost = readDocxAtMost,
}) => ToolSpec(
  name: ToolName.of('read_docx'),
  description:
      "Reads a Word document (.docx) in this folder's files as text, in "
      'light Markdown: at most maxChars characters from offset, and how much '
      'is left. To read on, call again with the offset it gives. When you '
      'answer from only part of a document, tell the user how far you read. '
      'It keeps headings, lists, tables, footnotes and text boxes. A part '
      'it cannot show as words is marked where it sits: [comment c1 by …], '
      '[equation eq1], [chart ch1], [image im1: its alt text], and a tracked '
      'change nobody has accepted yet as [inserted i1 by …: the new words] '
      'or [deleted d1 by …]. The first line lists these, and any headers and '
      'footers. Their content is not included: a comment, the deleted '
      'words, an equation, a chart, a header or a footer can change what '
      'the document means, so say so when an answer might depend on one.',
  input: Input.fields3(
    Field(
      const VouchedText.constant('name'),
      Schema.string(minLength: const VouchedNumber.constant(1)),
      description: 'The file name, as list_folder gives it.',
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
    (String name, int offset, int maxChars) => ReadDocxCall(
      NameInFolder.parse(name) ??
          (throw JsonFieldException.at(
            _callInput.named('name'),
            const WantedPhrase('a file name, with no `/`'),
          )),
      offset: offset,
      maxChars: maxChars,
    ),
  ),
  output: Output((passage) => passage.forModel),
);

/// [bound], which whoever hosts the tool set, as a bound a refusal may
/// repeat: the model wrote none of it.
VouchedNumber _hostWrote(int bound) =>
    VouchedJsonValue.notWrittenBySender(JsonValue.parse(bound))
        .asVouchedInteger();

/// Part of a `.docx` file's text, as `read_docx` answers [call].
final class DocxPassage {
  const DocxPassage._(this.name, this.window);

  /// The part of [bytes], a `.docx`, that [call] asks for. Throws a
  /// [FormatException] when the bytes are not a Word document, saying why.
  factory DocxPassage.read(ReadDocxCall call, List<int> bytes) => DocxPassage._(
    call.name,
    TextWindow.of(
      WordDocument.read(bytes).text,
      offset: call.offset,
      maxChars: call.maxChars,
    ),
  );

  final NameInFolder name;
  final TextWindow window;

  /// The text, then a line saying which part it is and how to read on.
  String get forModel {
    final TextWindow(:start, :end, :total, :left) = window;
    final where = switch ((start, left)) {
      _ when total == 0 => '[$name has no text.]',
      _ when start == total =>
        '[Nothing from that offset: $name is $total characters.]',
      (0, 0) => '[The whole of $name, $total characters.]',
      (_, 0) => '[Characters $start to $end of $total of $name: the end.]',
      _ =>
        '[Characters $start to $end of $total of $name, '
            '${end * 100 ~/ total}% of the way through; $left left, '
            'from offset $end.]',
    };
    return window.text.isEmpty ? where : '${window.text}\n\n$where';
  }
}
