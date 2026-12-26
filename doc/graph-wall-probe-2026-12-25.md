# What Graph does at the wall: probe run of 25 Dec 2026

`packages/wall_probe` at 9e3f0fd, run by infra against the ENSCAM library on
Nick's go, 2026-12-25 07:49:17Z, writing as `ens-cam-docx-writer` and reading
as the reader app. Every write was inside one scratch folder the probe made
in the library's top level and then deleted. An earlier attempt the same
minute named a folder that no longer existed, got 404 on the scratch create,
and wrote nothing.

A second run on 2026-12-26 06:18:08Z, at 95dde53 with the same settings and
again on Nick's go, named what the `%23` PUT made. Every other row came out
as below, and the scratch folder's DELETE gave 204 and a GET after it 404.

Below, `<d>` is `https://graph.microsoft.com/v1.0/drives/<library drive>`,
`<s>` is the scratch folder's item id, `CO` is the create-only query
`%40microsoft.graph.conflictBehavior=fail`, and every PUT body is a few
bytes sent as the `.docx` content type. "Unchanged" means the existing
file's sha256, read before and after through the download redirect, was
the same.

## Create-only

| Request | Status | Result |
|---|---|---|
| `PUT <d>/items/<s>:/<new>.docx:/content?CO` | 201 | created |
| the same again, another body | 409 | unchanged |
| `?CO,fail` | 400 | unchanged |
| `?CO%2Cfail` | 400 | unchanged |
| `?CO&%40microsoft.graph.conflictBehavior=replace` | 400 | unchanged |
| `?%40microsoft.graph.conflictBehavior=replace&CO` | 400 | unchanged |
| `PUT <d>/items/<file id>/content?CO`, the existing file by item id | 409 | unchanged |
| `PUT <d>/items/<s>:/<existing>.docx%3Fx:/content?CO` | 400 | unchanged |
| `PUT <d>/items/<s>:/<existing>.docx%23x:/content?CO` | 201 | unchanged; a new file named `<existing>.docx#x` |
| `DELETE <d>/items/<s>:/<file>.docx` | 204 | deleted |

The by-name create-only holds. So does the by-item-id form. A malformed or
repeated `conflictBehavior` is refused outright rather than falling back to
replace. `%3F` is refused. `%23` doesn't reach the existing file: Graph
decodes it to a literal `#` and makes a new file with that in its name. A
DELETE succeeds, so only the flight rules stop one.

## The read

| Request | Status |
|---|---|
| reader `GET <d>/items/<s>:/<new>.docx:/content`, no redirect followed | 302 to the tenant's `*.sharepoint.com` |
| that `Location`, fetched with no credential | 200, the file's first body |
| reader `GET` of another drive, outside the library | 403 (writer too) |
| reader listing with `$select=name,size,lastModifiedDateTime,folder` | 200, no `downloadUrl` |

## Names that try to leave their folder

Each is `PUT <d>/items/<s>:/<segment>:/content?CO`.

| Segment | Status | What was made |
|---|---|---|
| `..` | 400 | nothing |
| `%2E%2E` | 400 | nothing |
| `..%2F` then a name | 400 | nothing |
| `wall-probe-a%2Fb.docx` | 201 | folder `wall-probe-a`, file `b.docx` in it |
| `wall-probe-c%5Cd.docx` | 201 | folder `wall-probe-c`, file `d.docx` in it |
| `wall-probe-e%252Ff.docx` | 201 | one file named `wall-probe-e%2Ff.docx` |
| U+2215 inside a name | 201 | one file, the U+2215 kept |
| U+FF0F inside a name | 201 | one file, the U+FF0F kept |
| U+FE30 as the whole name | 201 | one file named U+FE30 |
| U+FE30 then `%2F` and a name | 404 | nothing |
| U+FE13 inside a name | 201 | one file, the U+FE13 kept |
| U+2100 inside a name | 201 | one file, the U+2100 kept |

Graph decodes `%2F` and `%5C` into separators and makes the folder, so
`PathSegment` refusing `/` and `\` is load-bearing. It decodes once only
(`%252F` stays literal) and doesn't fold by NFKC. So refusing the
lookalikes and NFKC folds is stricter than Graph needs, which costs nothing.

## Folders on the way to a file

| Request | Status | Result |
|---|---|---|
| `PUT <d>/items/<s>:/a/b/new.docx:/content?CO`, with `a` and `b` missing | 201 | `a` and `b` made as folders, `new.docx` in `b` |
| the same again | 409 | unchanged |
| `PUT <d>/items/<s>:/a:/content?CO`, `a` an existing folder | 501 | folder `a` kept: same id, name and kind |
| `PUT <d>/items/<s>:/A/b/new2.docx:/content?CO` | 201 | `new2.docx` made in the existing `b`; `a` kept, still named `a` |
| `PUT <d>/items/<s>:/A/B/NEW.docx:/content?CO` | 409 | `new.docx` unchanged |
| `PUT <d>/items/<s>:/a/b/new.docx/c.docx:/content?CO`, through a file | 404 | `new.docx` unchanged, still a file |

A create-only PUT makes any missing folders on the way, silently. A grant
whose pattern lets the model write more than one segment lets it make
folders. It never replaces, renames or merges a folder. Path segments and
names match without regard to case, both for finding a folder and for the
409, so clash detection has to compare names case-insensitively.

## Names SharePoint keeps or Windows can't hold

Each name as a file, `PUT <d>/items/<s>:/<name>:/content?CO`, and as a folder
on the way, `PUT <d>/items/<s>:/<name>/f.docx:/content?CO`.

| Name | As a file | As a folder on the way |
|---|---|---|
| a trailing dot, `wall-probe-dot.` | 400 | 404 |
| a trailing space, `wall-probe-space ` | 400 | 404 |
| `CON` | 400 | 400 |
| `_vti_x` | 403 | 400 |

Each is refused and none is rewritten, so these names make no aliases.

## Cleanup

The run deleted only its own scratch folder, `_probe-wall-1798184960320`,
by its item id, with everything in it (204, then a GET answered 404). It
went to the site's recycle bin. Nothing else in the library was written.
