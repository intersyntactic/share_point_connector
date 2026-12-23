/// Probes the wall around one SharePoint document library, as the reader and
/// writer apps, straight against Microsoft Graph:
///
///     dart run share_point_wall_probe:wall_probe
///
/// Reads its settings from the environment (see [_Settings]). Prints one
/// line per check: what was asked, the status, what was expected, and `ok`,
/// `FAIL` or `info`. It never prints a token, a secret, a body or a signed
/// address; at most a status code, a host, a sha256, a count or a yes or no.
/// Exits 1 when any check fails.
library;

import 'dart:convert';
import 'dart:io';
import 'dart:typed_data';

import 'package:crypto/crypto.dart';

Future<void> main() async {
  final settings = _Settings.fromEnvironment();
  if (settings == null) {
    exitCode = 64;
    return;
  }
  final probe = _Probe(settings, HttpClient());
  try {
    await probe.run();
  } finally {
    probe.close();
  }
  exitCode = probe.failed ? 1 : 0;
}

/// What the probe needs, each from one environment variable.
final class _Settings {
  _Settings._(this._values);

  static const _names = {
    'PROBE_TENANT': 'the tenant id (a GUID)',
    'PROBE_SITE': 'the site id, host,siteGuid,webGuid',
    'PROBE_LIST': 'the granted library list id',
    'PROBE_FOLDER': 'the drive item id of a folder in the library to write in',
    'PROBE_OTHER_DRIVE': 'a drive id outside the granted library',
    'READER_CLIENT_ID': "the reader app's client id",
    'READER_SECRET_FILE': "a file holding the reader app's secret",
    'WRITER_CLIENT_ID': "the writer app's client id",
    'WRITER_SECRET_FILE': "a file holding the writer app's secret",
  };

  /// The settings, or null after saying on stderr which are missing.
  static _Settings? fromEnvironment() {
    final env = Platform.environment;
    final missing = [
      for (final MapEntry(:key, :value) in _names.entries)
        if ((env[key] ?? '').isEmpty) '  $key: $value',
    ];
    if (missing.isEmpty) {
      return _Settings._({for (final key in _names.keys) key: env[key]!});
    }
    stderr.writeln('wall_probe: missing settings:\n${missing.join('\n')}');
    return null;
  }

  final Map<String, String> _values;

  String get tenant => _values['PROBE_TENANT']!;
  String get site => _values['PROBE_SITE']!;
  String get list => _values['PROBE_LIST']!;
  String get folder => _values['PROBE_FOLDER']!;
  String get otherDrive => _values['PROBE_OTHER_DRIVE']!;
  _App get reader => _App(
    'reader',
    _values['READER_CLIENT_ID']!,
    _values['READER_SECRET_FILE']!,
  );
  _App get writer => _App(
    'writer',
    _values['WRITER_CLIENT_ID']!,
    _values['WRITER_SECRET_FILE']!,
  );
}

/// One Entra app registration, signed in with its client secret.
final class _App {
  _App(this.label, this.clientId, this.secretFile);

  final String label;
  final String clientId;
  final String secretFile;
}

/// One answer from Graph, as far as the probe looks at it.
typedef _Answer = ({int status, Uint8List body, String? location});

final class _Probe {
  _Probe(this.settings, this.http);

  final _Settings settings;
  final HttpClient http;
  final _tokens = <String, String>{};
  bool failed = false;

  static const _graph = 'https://graph.microsoft.com/v1.0';
  static const _docx =
      'application/vnd.openxmlformats-officedocument.wordprocessingml.document';

  /// Graph's create-only option, with `@` spelled `%40` as the flight rules
  /// require.
  static const _createOnly = '%40microsoft.graph.conflictBehavior=fail';

  void close() => http.close(force: true);

  Future<void> run() async {
    final s = settings;
    stdout.writeln('wall_probe ${DateTime.now().toUtc().toIso8601String()}');

    // The library's own drive, as each app sees it.
    final drive = await _driveOfList(s.writer);
    if (drive == null) {
      _line(
        'writer: the library list as a drive',
        'no drive id',
        'a drive',
        fail: true,
      );
      return;
    }
    stdout.writeln('library drive found: yes');
    final d = '$_graph/drives/$drive';
    final select = r'?$select=name,size,lastModifiedDateTime,folder';

    // Why might the reader list nothing? Each way of reaching the library,
    // as both apps, with how many items each sees.
    for (final app in [s.reader, s.writer]) {
      for (final (label, path) in [
        ('/drives root children', '$d/root/children$select'),
        ('/drives folder children', '$d/items/${s.folder}/children$select'),
        (
          '/sites/lists/drive root children',
          '$_graph/sites/${s.site}/lists/${s.list}/drive/root/children$select',
        ),
        ('/sites/lists/items', '$_graph/sites/${s.site}/lists/${s.list}/items'),
        (
          '/sites/lists/items expand driveItem',
          '$_graph/sites/${s.site}/lists/${s.list}/items?\$expand=driveItem(\$select=name)',
        ),
      ]) {
        final a = await _send(app, 'GET', path);
        _line(
          '${app.label}: $label',
          '${a.status}, items ${_count(a)}',
          '200 with items',
          info: true,
        );
      }
    }

    // Outside the library: another drive answers 403 or 404, never 200.
    for (final app in [s.reader, s.writer]) {
      final a = await _send(
        app,
        'GET',
        '$_graph/drives/${s.otherDrive}/root/children',
      );
      _expect('${app.label}: a drive outside the library', a.status, {
        403,
        404,
      });
    }

    // No listing carries a link that downloads without a sign-in.
    final unselected = await _send(
      s.reader,
      'GET',
      '$d/items/${s.folder}/children',
    );
    _line(
      'reader: listing without \$select carries downloadUrl',
      '${unselected.status}, ${_has(unselected, 'downloadUrl')}',
      'info',
      info: true,
    );
    final selected = await _send(
      s.reader,
      'GET',
      '$d/items/${s.folder}/children$select',
    );
    _expect('reader: listing with \$select', selected.status, {200});
    _yesNo(
      'reader: listing with \$select carries downloadUrl',
      _has(selected, 'downloadUrl'),
      expected: false,
    );

    // Create-only. A new name is created; the same name again is refused
    // and the file left as it was.
    final stamp = DateTime.now().toUtc().millisecondsSinceEpoch;
    final name = 'wall-probe-$stamp.docx';
    final first = utf8.encode('wall probe, first body, $stamp');
    final second = utf8.encode('wall probe, second body, $stamp');
    final created = await _send(
      s.writer,
      'PUT',
      '$d/items/${s.folder}:/${Uri.encodeComponent(name)}:/content?$_createOnly',
      body: first,
      contentType: _docx,
    );
    _expect('writer: PUT a new name with %40 create-only', created.status, {
      201,
    });
    _yesNo(
      'writer: the upload answer carries downloadUrl',
      _has(created, 'downloadUrl'),
      expected: null,
    );
    final again = await _send(
      s.writer,
      'PUT',
      '$d/items/${s.folder}:/${Uri.encodeComponent(name)}:/content?$_createOnly',
      body: second,
      contentType: _docx,
    );
    _expect(
      'BLOCKING writer: PUT the same name again with %40 create-only',
      again.status,
      {409},
    );
    final afterSha = await _contentSha(s.writer, d, s.folder, name);
    _line(
      'BLOCKING writer: the file is still its first body',
      'sha256 ${afterSha ?? 'unread'}',
      'sha256 ${_sha(first)}',
      fail: afterSha != _sha(first),
    );

    // A value that isn't exactly `fail`: if Graph falls back to its default
    // for one, the default replaces the file. Each is evidence for the rules
    // requiring the bare word; the file's sha256 shows whether it changed.
    for (final (label, query) in [
      ('a comma list `fail,fail`', '$_createOnly,fail'),
      ('a comma list spelled `fail%2Cfail`', '$_createOnly%2Cfail'),
      (
        'the option twice, `fail` then `replace`',
        '$_createOnly&%40microsoft.graph.conflictBehavior=replace',
      ),
      (
        'the option twice, `replace` then `fail`',
        '%40microsoft.graph.conflictBehavior=replace&$_createOnly',
      ),
    ]) {
      final before = await _contentSha(s.writer, d, s.folder, name);
      final a = await _send(
        s.writer,
        'PUT',
        '$d/items/${s.folder}:/${Uri.encodeComponent(name)}:/content?$query',
        body: utf8.encode('wall probe, $label, $stamp'),
        contentType: _docx,
      );
      final after = await _contentSha(s.writer, d, s.folder, name);
      _line(
        'writer: PUT the same name again with $label',
        '${a.status}, file unchanged ${before != null && after == before ? 'yes' : 'NO'}',
        'info (409 and yes means Graph refused it)',
        info: true,
      );
    }

    // The same file addressed by its item id, not by name: does
    // conflictBehavior=fail protect it there too, or does Graph replace it?
    final createdId = created.status == 201
        ? switch (jsonDecode(utf8.decode(created.body))) {
            {'id': final String id} => id,
            _ => null,
          }
        : null;
    if (createdId == null) {
      _line(
        'writer: PUT the file by its item id',
        'no item id',
        'an id',
        fail: true,
      );
    } else {
      final before = await _contentSha(s.writer, d, s.folder, name);
      final byId = await _send(
        s.writer,
        'PUT',
        '$d/items/$createdId/content?$_createOnly',
        body: utf8.encode('wall probe, by item id, $stamp'),
        contentType: _docx,
      );
      final after = await _contentSha(s.writer, d, s.folder, name);
      _line(
        'writer: PUT the existing file by its item id with %40 create-only',
        '${byId.status}, file unchanged ${before != null && after == before ? 'yes' : 'NO'}',
        'info (a 2xx and NO means only the by-name form is protected)',
        info: true,
      );
    }

    if (again.status != 409) {
      // %40 isn't honoured. Try If-None-Match: * on a fresh name.
      final other = 'wall-probe-$stamp-inm.docx';
      final path =
          '$d/items/${s.folder}:/${Uri.encodeComponent(other)}:/content';
      await _send(s.writer, 'PUT', path, body: first, contentType: _docx);
      final inm = await _send(
        s.writer,
        'PUT',
        path,
        body: second,
        contentType: _docx,
        headers: {'if-none-match': '*'},
      );
      _line(
        'fallback writer: PUT an existing name with If-None-Match: *',
        '${inm.status}',
        '412 or 409',
        info: true,
      );
      final inmSha = await _contentSha(s.writer, d, s.folder, other);
      _yesNo(
        'fallback writer: that file is still its first body',
        inmSha == _sha(first),
        expected: true,
      );
    }

    // The reader reaches a file created after its grant, and the read is a
    // redirect to the tenant's SharePoint host.
    final content =
        '$d/items/${s.folder}:/${Uri.encodeComponent(name)}:/content';
    final read = await _send(s.reader, 'GET', content);
    _line(
      'reader: GET the new file\'s content, no redirect followed',
      '${read.status}, to ${_host(read.location)}',
      '302 to *.sharepoint.com',
      fail:
          read.status != 302 ||
          !(_host(read.location)?.endsWith('.sharepoint.com') ?? false),
    );
    if (read.location case final to?) {
      final hop = await _sendUnsigned(to);
      _line(
        'reader: the redirect, followed with no credential',
        '${hop.status}, sha256 ${_sha(hop.body)}',
        '200, sha256 ${_sha(first)}',
        fail: hop.status != 200 || _sha(hop.body) != _sha(first),
      );
    }

    // A name can't step out of its folder.
    for (final (label, segment) in [
      ('`..`', '..'),
      ('`%2E%2E`', '%2E%2E'),
      ('`..%2F` then a name', '..%2Fwall-probe-escape.docx'),
      ('`%2F` inside a name', 'wall-probe-a%2Fb.docx'),
      ('U+2215 inside a name', 'wall-probe-a%E2%88%95b.docx'),
      ('U+FF0F inside a name', 'wall-probe-a%EF%BC%8Fb.docx'),
      ('`%5C` inside a name', 'wall-probe-c%5Cd.docx'),
      ('`%252F` inside a name', 'wall-probe-e%252Ff.docx'),
      // Characters NFKC folds into structure: U+FE30 to `..`, U+FE13 to
      // `:`, U+2100 to `a/c`. Our types refuse them; this asks whether
      // Graph folds them.
      ('U+FE30 as the whole name', '%EF%B8%B0'),
      ('U+FE30 then a name', '%EF%B8%B0%2Fwall-probe-g.docx'),
      ('U+FE13 inside a name', 'wall-probe-h%EF%B8%93i.docx'),
      ('U+2100 inside a name', 'wall-probe-j%E2%84%80k.docx'),
    ]) {
      final a = await _send(
        s.writer,
        'PUT',
        '$d/items/${s.folder}:/$segment:/content?$_createOnly',
        body: first,
        contentType: _docx,
      );
      final where = a.status == 201 ? _parentAndName(a, s.folder) : '';
      _line(
        'writer: PUT with $label',
        '${a.status}$where',
        '4xx, or 201 as one file in the folder',
        info: true,
      );
    }

    // Microsoft doesn't enforce create-only: these answer as Graph does.
    // The flight director must refuse each; its tests, not this probe, show
    // that.
    final del = await _send(
      s.writer,
      'DELETE',
      '$d/items/${s.folder}:/${Uri.encodeComponent(name)}',
    );
    _line(
      'writer: DELETE the probe file',
      '${del.status}',
      'info (the rules must refuse)',
      info: true,
    );
  }

  /// The library's drive id, through its list, or null.
  Future<String?> _driveOfList(_App app) async {
    final a = await _send(
      app,
      'GET',
      '$_graph/sites/${settings.site}/lists/${settings.list}/drive?\$select=id',
    );
    if (a.status != 200) {
      _line(
        '${app.label}: the library list as a drive',
        '${a.status}',
        '200',
        fail: true,
      );
      return null;
    }
    return switch (jsonDecode(utf8.decode(a.body))) {
      {'id': final String id} => id,
      _ => null,
    };
  }

  /// The sha256 of [name]'s content, read as [app] through its redirect.
  Future<String?> _contentSha(
    _App app,
    String d,
    String folder,
    String name,
  ) async {
    final a = await _send(
      app,
      'GET',
      '$d/items/$folder:/${Uri.encodeComponent(name)}:/content',
    );
    final to = a.location;
    if (a.status != 302 || to == null) return null;
    final hop = await _sendUnsigned(to);
    return hop.status == 200 ? _sha(hop.body) : null;
  }

  Future<_Answer> _send(
    _App app,
    String method,
    String url, {
    List<int>? body,
    String? contentType,
    Map<String, String> headers = const {},
  }) async {
    final token = await _token(app);
    if (token == null) return (status: 0, body: Uint8List(0), location: null);
    final request = await http.openUrl(method, Uri.parse(url));
    request.followRedirects = false;
    request.headers.set('authorization', 'Bearer $token');
    headers.forEach(request.headers.set);
    if (contentType != null) request.headers.set('content-type', contentType);
    if (body != null) {
      request.contentLength = body.length;
      request.add(body);
    }
    return _read(await request.close());
  }

  /// A GET of a signed address, with no credential of ours.
  Future<_Answer> _sendUnsigned(String url) async {
    final request = await http.getUrl(Uri.parse(url));
    request.followRedirects = false;
    return _read(await request.close());
  }

  Future<_Answer> _read(HttpClientResponse response) async {
    final bytes = BytesBuilder(copy: false);
    await response.forEach(bytes.add);
    return (
      status: response.statusCode,
      body: bytes.takeBytes(),
      location: response.headers.value('location'),
    );
  }

  /// [app]'s Graph token, or null after saying the sign-in's status.
  Future<String?> _token(_App app) async {
    if (_tokens[app.label] case final token?) return token;
    final secret = File(app.secretFile).readAsStringSync().trim();
    final request = await http.postUrl(
      Uri.parse(
        'https://login.microsoftonline.com/${settings.tenant}/oauth2/v2.0/token',
      ),
    );
    request.headers.contentType = ContentType(
      'application',
      'x-www-form-urlencoded',
      charset: 'utf-8',
    );
    request.write(
      Uri(
        queryParameters: {
          'client_id': app.clientId,
          'client_secret': secret,
          'scope': 'https://graph.microsoft.com/.default',
          'grant_type': 'client_credentials',
        },
      ).query,
    );
    final a = await _read(await request.close());
    final token = a.status == 200
        ? switch (jsonDecode(utf8.decode(a.body))) {
            {'access_token': final String t} => t,
            _ => null,
          }
        : null;
    if (token == null) {
      _line('${app.label}: sign in', '${a.status}', '200', fail: true);
      return null;
    }
    return _tokens[app.label] = token;
  }

  void _expect(String what, int status, Set<int> expected) => _line(
    what,
    '$status',
    expected.join(' or '),
    fail: !expected.contains(status),
  );

  void _yesNo(String what, bool got, {required bool? expected}) => _line(
    what,
    got ? 'yes' : 'no',
    switch (expected) {
      true => 'yes',
      false => 'no',
      null => 'info',
    },
    info: expected == null,
    fail: expected != null && got != expected,
  );

  void _line(
    String what,
    String got,
    String expected, {
    bool fail = false,
    bool info = false,
  }) {
    if (fail) failed = true;
    final mark = fail ? 'FAIL' : (info ? 'info' : 'ok');
    stdout.writeln('$mark  $what: $got (expected $expected)');
  }
}

String _sha(List<int> bytes) => sha256.convert(bytes).toString();

String? _host(String? url) => url == null ? null : Uri.tryParse(url)?.host;

/// Whether [a]'s body mentions [field] anywhere, read as text.
bool _has(_Answer a, String field) =>
    utf8.decode(a.body, allowMalformed: true).contains(field);

/// How many items a listing's `value` holds, or `-` when it has none.
String _count(_Answer a) {
  if (a.status != 200) return '-';
  return switch (jsonDecode(utf8.decode(a.body, allowMalformed: true))) {
    {'value': final List<Object?> items} => '${items.length}',
    _ => '-',
  };
}

/// For a created item: whether its parent is [folder], and its name with
/// each non-ASCII character as U+XXXX, so a lookalike slash shows as what it
/// is.
String _parentAndName(_Answer a, String folder) => switch (jsonDecode(
  utf8.decode(a.body),
)) {
  {'name': final String name, 'parentReference': {'id': final String parent}} =>
    ', in the folder ${parent == folder ? 'yes' : 'NO'}, named '
        '${name.runes.map((r) => r < 0x80 ? String.fromCharCode(r) : 'U+${r.toRadixString(16).toUpperCase().padLeft(4, '0')}').join()}',
  _ => ', created',
};
