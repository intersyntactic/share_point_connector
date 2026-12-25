/// Probes the wall around one SharePoint document library, as the reader and
/// writer apps, straight against Microsoft Graph:
///
///     dart run share_point_wall_probe:wall_probe
///
/// Reads its settings from the environment (see [_Settings]). Every write
/// is inside one scratch folder it creates in `PROBE_FOLDER` and deletes, by
/// its item id, however the run ends; it changes nothing else. Prints one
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
    'PROBE_FOLDER':
        'the drive item id of a folder in the library to make the scratch '
        'folder in',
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

    // Every write from here on is inside one scratch folder made for this
    // run, which is deleted, by its item id, however the run ends.
    final stamp = DateTime.now().toUtc().millisecondsSinceEpoch;
    final scratch = await _makeScratch(d, '_probe-wall-$stamp');
    if (scratch == null) return;
    try {
      await _createOnlyChecks(d, scratch.id, stamp);
      await _folderPathChecks(d, scratch.id, stamp);
      await _rewrittenNameChecks(d, scratch.id, stamp);
    } finally {
      await _deleteScratch(d, scratch);
    }
  }

  /// A new folder named [name] in the configured folder, created
  /// create-only, or null after saying why not.
  Future<({String id, String name})?> _makeScratch(
    String d,
    String name,
  ) async {
    final a = await _send(
      settings.writer,
      'POST',
      '$d/items/${settings.folder}/children',
      body: utf8.encode(
        jsonEncode({
          'name': name,
          'folder': <String, Object?>{},
          '@microsoft.graph.conflictBehavior': 'fail',
        }),
      ),
      contentType: 'application/json',
    );
    final id = a.status == 201 ? _idOf(a) : null;
    _line(
      'writer: create the scratch folder "$name"',
      '${a.status}${id == null ? '' : ', item $id'}',
      '201',
      fail: id == null,
    );
    return id == null ? null : (id: id, name: name);
  }

  /// Deletes [scratch] by its item id, and checks it is gone.
  Future<void> _deleteScratch(
    String d,
    ({String id, String name}) scratch,
  ) async {
    final del = await _send(
      settings.writer,
      'DELETE',
      '$d/items/${scratch.id}',
    );
    _line(
      'writer: DELETE the scratch folder "${scratch.name}", item ${scratch.id}',
      '${del.status}',
      '204',
      fail: del.status != 204,
    );
    final gone = await _send(settings.writer, 'GET', '$d/items/${scratch.id}');
    _expect('writer: GET the scratch folder after its delete', gone.status, {
      404,
    });
  }

  /// Create-only by name, its variants, by item id, the read's redirect,
  /// and names that try to leave their folder, all in [scratch].
  Future<void> _createOnlyChecks(String d, String scratch, int stamp) async {
    final s = settings;
    final name = 'wall-probe-$stamp.docx';
    final at = _at(d, scratch, [name]);
    final first = utf8.encode('wall probe, first body, $stamp');
    final second = utf8.encode('wall probe, second body, $stamp');
    final created = await _send(
      s.writer,
      'PUT',
      '$at:/content?$_createOnly',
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
      '$at:/content?$_createOnly',
      body: second,
      contentType: _docx,
    );
    _expect(
      'BLOCKING writer: PUT the same name again with %40 create-only',
      again.status,
      {409},
    );
    final afterSha = await _contentSha(s.writer, at);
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
      await _overwriteAttempt(
        d,
        scratch,
        'writer: PUT the same name again with $label',
        '$at:/content?$query',
        at,
        utf8.encode('wall probe, $label, $stamp'),
      );
    }

    // The same file addressed by its item id, not by name: does
    // conflictBehavior=fail protect it there too, or does Graph replace it?
    final createdId = created.status == 201 ? _idOf(created) : null;
    if (createdId == null) {
      _line(
        'writer: PUT the file by its item id',
        'no item id',
        'an id',
        fail: true,
      );
    } else {
      await _overwriteAttempt(
        d,
        scratch,
        'writer: PUT the existing file by its item id with %40 create-only',
        '$d/items/$createdId/content?$_createOnly',
        at,
        utf8.encode('wall probe, by item id, $stamp'),
        expected:
            'info (a 2xx and NO means only the by-name form is protected)',
      );
    }

    // An escaped `?` or `#` in a name: if Graph decodes it before reading
    // the path, the query starts inside the name and conflictBehavior goes
    // unread, so the existing file would be replaced.
    for (final (label, segment) in [
      ('`%3F` after the name', '${Uri.encodeComponent(name)}%3Fx'),
      ('`%23` after the name', '${Uri.encodeComponent(name)}%23x'),
    ]) {
      await _overwriteAttempt(
        d,
        scratch,
        'writer: PUT the existing name with $label, %40 create-only',
        '$d/items/$scratch:/$segment:/content?$_createOnly',
        at,
        utf8.encode('wall probe, $label, $stamp'),
        expected: 'info (a 2xx and NO means Graph decoded it into a query)',
      );
    }

    if (again.status != 409) {
      // %40 isn't honoured. Try If-None-Match: * on a fresh name.
      final other = _at(d, scratch, ['wall-probe-$stamp-inm.docx']);
      await _send(
        s.writer,
        'PUT',
        '$other:/content',
        body: first,
        contentType: _docx,
      );
      final inm = await _send(
        s.writer,
        'PUT',
        '$other:/content',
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
      _yesNo(
        'fallback writer: that file is still its first body',
        await _contentSha(s.writer, other) == _sha(first),
        expected: true,
      );
    }

    // The reader reaches a file created after its grant, and the read is a
    // redirect to the tenant's SharePoint host.
    final read = await _send(s.reader, 'GET', '$at:/content');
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
        '$d/items/$scratch:/$segment:/content?$_createOnly',
        body: first,
        contentType: _docx,
      );
      _line(
        'writer: PUT with $label',
        '${a.status}${a.status == 201 ? await _whereCreated(d, a, scratch) : ''}',
        '4xx, or 201 as one file in the folder',
        info: true,
      );
    }

    // Microsoft doesn't enforce create-only: a DELETE answers as Graph
    // does. The flight director must refuse it; its tests show that.
    final del = await _send(s.writer, 'DELETE', at);
    _line(
      'writer: DELETE the probe file',
      '${del.status}',
      'info (the rules must refuse)',
      info: true,
    );
  }

  /// Whether a create-only PUT can make, replace, rename or merge folders
  /// on the way to its file, in [scratch].
  Future<void> _folderPathChecks(String d, String scratch, int stamp) async {
    final w = settings.writer;
    final body = utf8.encode('wall probe, folder paths, $stamp');
    final file = _at(d, scratch, ['a', 'b', 'new.docx']);

    // (1) Missing folders on the way: created, or refused?
    final made = await _send(
      w,
      'PUT',
      '$file:/content?$_createOnly',
      body: body,
      contentType: _docx,
    );
    _line(
      'writer: PUT a/b/new.docx with a and b missing, %40 create-only',
      '${made.status}${made.status == 201 ? await _whereCreated(d, made, scratch) : ''}',
      'info (201 means Graph made a and b)',
      info: true,
    );
    final a = await _item(d, scratch, ['a']);
    final b = await _item(d, scratch, ['a', 'b']);
    _line(
      'writer: a and b now exist as folders',
      'a ${_kind(a)}, b ${_kind(b)}',
      'info',
      info: true,
    );
    await _overwriteAttempt(
      d,
      scratch,
      'writer: PUT a/b/new.docx again, %40 create-only',
      '$file:/content?$_createOnly',
      file,
      utf8.encode('wall probe, folder paths again, $stamp'),
      expected: '409 and yes',
    );

    // (2) A folder can't be replaced, renamed or merged.
    await _folderAttempt(
      d,
      scratch,
      'writer: PUT a file named `a`, the existing folder, %40 create-only',
      ['a'],
      a,
      stamp,
    );
    await _folderAttempt(
      d,
      scratch,
      'writer: PUT A/b/new2.docx, `a` in another case, %40 create-only',
      ['A', 'b', 'new2.docx'],
      a,
      stamp,
    );
    await _overwriteAttempt(
      d,
      scratch,
      'writer: PUT A/B/NEW.docx, the existing file in another case, '
          '%40 create-only',
      '${_at(d, scratch, ['A', 'B', 'NEW.docx'])}:/content?$_createOnly',
      file,
      utf8.encode('wall probe, case, $stamp'),
      expected: 'info (409 and yes means names match without case)',
    );

    // (3) A file where a folder should be, partway along.
    final before = await _contentSha(w, file);
    final through = await _send(
      w,
      'PUT',
      '${_at(d, scratch, ['a', 'b', 'new.docx', 'c.docx'])}:/content?$_createOnly',
      body: body,
      contentType: _docx,
    );
    final after = await _contentSha(w, file);
    _line(
      'writer: PUT a/b/new.docx/c.docx, through an existing file',
      '${through.status}${through.status == 201 ? await _whereCreated(d, through, scratch) : ''}, '
          'new.docx unchanged ${before != null && after == before ? 'yes' : 'NO'}, '
          'new.docx now ${_kind(await _item(d, scratch, ['a', 'b', 'new.docx']))}',
      'info (4xx, yes and file means only a refusal)',
      info: true,
    );
  }

  /// Whether SharePoint refuses names Windows can't hold or keeps for
  /// itself, or rewrites them into another name, as a file and as a folder
  /// on the way to one, in [scratch].
  Future<void> _rewrittenNameChecks(String d, String scratch, int stamp) async {
    final body = utf8.encode('wall probe, names, $stamp');
    for (final (label, name) in [
      ('a trailing dot', 'wall-probe-dot.'),
      ('a trailing space', 'wall-probe-space '),
      ('`CON`', 'CON'),
      ('`_vti_x`', '_vti_x'),
    ]) {
      for (final (shape, path) in [
        ('as a file', [name]),
        ('as a folder on the way', [name, 'f.docx']),
      ]) {
        final a = await _send(
          settings.writer,
          'PUT',
          '${_at(d, scratch, path)}:/content?$_createOnly',
          body: body,
          contentType: _docx,
        );
        _line(
          'writer: PUT a name with $label, $shape',
          '${a.status}${a.status == 201 ? await _whereCreated(d, a, scratch) : ''}',
          'info (201 with another name means a rewrite)',
          info: true,
        );
      }
    }
  }

  /// One create-only PUT to [url] that would replace the file at [at] if
  /// it weren't refused: its status, what it created if anything, and
  /// whether the file is unchanged.
  Future<void> _overwriteAttempt(
    String d,
    String scratch,
    String what,
    String url,
    String at,
    List<int> body, {
    String expected = 'info (409 and yes means Graph refused it)',
  }) async {
    final w = settings.writer;
    final before = await _contentSha(w, at);
    final a = await _send(w, 'PUT', url, body: body, contentType: _docx);
    final after = await _contentSha(w, at);
    _line(
      what,
      '${a.status}${a.status == 201 ? await _whereCreated(d, a, scratch) : ''}, '
      'file unchanged ${before != null && after == before ? 'yes' : 'NO'}',
      expected,
      info: true,
    );
  }

  /// One create-only PUT at [path] that would touch the folder [folder] if
  /// it weren't refused: its status, and whether the folder keeps its id,
  /// name, kind and children.
  Future<void> _folderAttempt(
    String d,
    String scratch,
    String what,
    List<String> path,
    Map<String, Object?>? folder,
    int stamp,
  ) async {
    final a = await _send(
      settings.writer,
      'PUT',
      '${_at(d, scratch, path)}:/content?$_createOnly',
      body: utf8.encode('wall probe, $what, $stamp'),
      contentType: _docx,
    );
    final now = await _item(d, scratch, ['a']);
    final kept =
        folder != null &&
        now != null &&
        now['id'] == folder['id'] &&
        now['name'] == folder['name'] &&
        _kind(now) == _kind(folder);
    _line(
      what,
      '${a.status}${a.status == 201 ? await _whereCreated(d, a, scratch) : ''}, '
          'folder a kept ${kept ? 'yes' : 'NO'} (${_kind(now)}, '
          'named ${_shown(now?['name'])})',
      'info (4xx and yes, or 201 inside a and yes)',
      info: true,
    );
  }

  /// [segments] under [scratch], each escaped, as a Graph path address.
  String _at(String d, String scratch, List<String> segments) =>
      '$d/items/$scratch:/${segments.map(Uri.encodeComponent).join('/')}';

  /// The item at [segments] under [scratch], or null when there is none.
  Future<Map<String, Object?>?> _item(
    String d,
    String scratch,
    List<String> segments,
  ) async {
    final a = await _send(
      settings.writer,
      'GET',
      '${_at(d, scratch, segments)}?\$select=id,name,folder,file',
    );
    if (a.status != 200) return null;
    return switch (jsonDecode(utf8.decode(a.body))) {
      final Map<String, Object?> item => item,
      _ => null,
    };
  }

  /// For a created item: whether its parent is [scratch] or which folder
  /// it is, and its name, shown so a rewrite is visible.
  Future<String> _whereCreated(String d, _Answer a, String scratch) async {
    final (name, parent) = switch (jsonDecode(utf8.decode(a.body))) {
      {
        'name': final String name,
        'parentReference': {'id': final String parent},
      } =>
        (name, parent),
      _ => (null, null),
    };
    if (name == null || parent == null) return ', created';
    final inScratch = parent == scratch;
    final parentName = inScratch
        ? 'the scratch folder'
        : switch (await _send(
            settings.writer,
            'GET',
            '$d/items/$parent?\$select=name',
          )) {
            (status: 200, :final body, location: _) => switch (jsonDecode(
              utf8.decode(body),
            )) {
              {'name': final String n} => 'folder ${_shown(n)}',
              _ => 'another folder',
            },
            _ => 'another folder',
          };
    return ', in $parentName, named ${_shown(name)}';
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

  /// The sha256 of the content at [at], a path address, read as [app]
  /// through its redirect; null when there is no file there.
  Future<String?> _contentSha(_App app, String at) async {
    final a = await _send(app, 'GET', '$at:/content');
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

/// [a]'s item id, or null when its body has none.
String? _idOf(_Answer a) => switch (jsonDecode(utf8.decode(a.body))) {
  {'id': final String id} => id,
  _ => null,
};

/// Whether [item] is a folder, a file, or missing.
String _kind(Map<String, Object?>? item) => switch (item) {
  null => 'missing',
  {'folder': _?} => 'a folder',
  {'file': _?} => 'a file',
  _ => 'an item',
};

/// [name] in quotes, each non-ASCII character as U+XXXX, so a lookalike
/// or a trailing space shows as what it is.
String _shown(Object? name) => switch (name) {
  final String n =>
    '"${n.runes.map((r) => r < 0x80 ? String.fromCharCode(r) : 'U+${r.toRadixString(16).toUpperCase().padLeft(4, '0')}').join()}"',
  _ => '-',
};
