# is_share_point_reading

The acting half of SharePoint's connector
([share_point_connector](https://github.com/intersyntactic/share_point_connector)),
which has no relay: nothing reaches it from outside. Every request it makes
is an action the airlock decides, outbound to Microsoft Graph.

The files in one Microsoft 365 folder,
listed and read through Microsoft Graph as tools, with the grants that let
them fetch exactly those files and nothing else. A folder can be in a
SharePoint library or in OneDrive, which is SharePoint underneath.

What is inside a file is not this package's business. A Word document's
text comes from [is_docx_module](https://pub.dev/packages/is_docx_module),
which turns bytes into a document without knowing where the bytes came
from. This package knows where they live and how to fetch them.

## Tools over a folder's files

`listFolder(files)` and `readDocx(files, byDefault:, atMost:)` are
the two tools, each an is_tool_call_handler `ToolHandler`. `files` is a `DriveFolder`:
one folder in a SharePoint or OneDrive drive, its drive and item ids
(`GraphId`s) as configured, and the account that reads it, such as an app
granted that folder through Files.SelectedOperations.Selected. Each call
needs one `FetchAction`, a GET to `graph.microsoft.com` with no body,
carried out through the `CarriesOutActions` the host passes to `reply`:
the listing kept as text, the
file, addressed by its name in the folder, kept as bytes. A response with
any other body, or none, is an error saying what Graph answered, never an
empty document. A name that is not a `.docx` is refused before anything is
fetched.

Each tool has its own is_flight_rules `GrantToFetch`, going as the
account, since a grant carries one rule for what of a response comes back:

- `files.listingGrant`: the folder's listing, which must carry a `$select`
  of only the fields the model is shown (without one, Graph adds `downloadUrl`
  and `downloadUrlNoAuth`, which need no credential, to every file). It keeps
  only those fields of each item, and of a folder's `folder` facet only
  `childCount`, and turns Graph's `@odata.nextLink` into `@morePages`, true
  or false, so the link itself never comes back.
- `files.fileGrant`: a file in the folder by name,
  `…/items/{folder}:/{name}:/content`, its body kept whole.

Both are built from the same paths the tools fetch, so they can't drift
from them. It is for
whoever writes the rules, at configuration time, for a person to approve; a
running tool proposes requests and never grants them.

What the model is given:

- `listFolderSpec` (`list_folder`, no input): a `FolderListing`, read
  from a Graph `children` page as `listingGrant` keeps it, with
  `FolderListing.fromGraph`, newest
  first, each item's name, size and when it changed, and whether Graph has
  more than one page.
- `readDocxSpec(byDefault:, atMost:)` (`read_docx {name, offset?,
  maxChars?}`): a `DocxPassage`, made with `DocxPassage.read(call,
  bytes)`. `maxChars` is 20,000 unasked and 100,000 at most, both shown
  to the model in the schema; a host can pass its own. The text comes
  back in is_docx_module's `TextWindow`, cut after a line break when
  there is one in the window's second half, ending with a line saying which
  characters it is, how far through the document that is, and the offset to
  read on from. The tool's description asks the model to tell the user how
  far it read when it answers from only part of a document. It also names
  what reading leaves out (images, charts, equations, comments, headers and
  footers), so the model can say an answer may depend on them rather than
  say they aren't there.

A name is a `NameInFolder`: a file or folder in the folder, never a path. The same
call on the same bytes always gives the same text, since the loop replays a
tool's result from the logbook.

## The listing as a tool sent as data

`files.listingTool` is `list_folder` as an is_tool_definition_vocabulary `OneActionTool`,
stage 1 of tools as data: no input, and one `fetch` action of the folder's
listing as the account, whose JSON the model reads as `listingGrant` keeps
it. Its description says it returns the first page only, and that
`@morePages` is true when the folder holds more. `files.listingGrant` is the
grant it needs and nothing more: the listing, and no file in the folder. Both come
from the same ids, and the tests check that the tool's path is one its grant
matches.

```sh
dart run is_share_point_reading:listing_rules <drive> <folder> <account> <row>
```

prints the two for is_flight_rules: `givenTools` for a trajectory's makeup,
and `rules`, one `MayFetch` row of the live rules table named `<row>` and
covering any trajectory. It prints no row for `fileGrant`, since no host
carries `read_docx` as data yet, and a row no tool uses would let a
trajectory fetch any file's bytes.

## Downloads leave Graph

Graph answers a file's `:/content` with a 302 to a signed SharePoint
address: `https://<tenant>.sharepoint.com` for a team site's library,
`https://<tenant>-my.sharepoint.com` for OneDrive. The signature is the
`tempauth` query parameter, and that address answers with the whole file to
a request that carries no account. A fetch grant here follows no redirect.
Where Graph's redirects may go is a fact about the tenant, so it is a row
of its own: an is_flight_rules `MayFollowRedirect` naming that one
SharePoint origin. It applies to every fetch in the trajectories its
`where` covers that has no redirect rule of its own, so keep that `where`
to the trajectories that read documents.

## Tests

`dart test` builds small `.docx` files in the test (`test/docx_fixture.dart`)
and fakes the fetches, so it needs neither a tenant nor a network. The fake
carries out each fetch as the airlock would under a real is_flight_rules
rules table: a fetch no row grants never runs, and a granted one's answer
comes back as the row's `keeps` lets it through.
