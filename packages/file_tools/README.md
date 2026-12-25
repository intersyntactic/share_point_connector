# is_share_point_file_tools

The acting half of SharePoint's connector
([share_point_connector](https://github.com/intersyntactic/share_point_connector)),
which has no relay: nothing reaches it from outside. Every request it makes
is an action the airlock decides, outbound to Microsoft Graph.

The tools for one Microsoft 365 folder, each sent as data, with the
grant that lets it reach exactly what it needs and nothing else. A folder
can be in a SharePoint library or in OneDrive, which is SharePoint
underneath. A tool here is an is_tool_definition_vocabulary
`OneActionTool`: its one action is proposed for the flight director to
decide, and nothing in this package fetches or runs anything.

Three tools, for one kind of file so far, Word documents:

- `list_folder` lists the folder;
- `fetch_file` fetches a `.docx` by name into a file the web request driver
  keeps, named by its sha256, and answers with that hash, the size and the
  type, never the bytes;
- `put_file` sends a file a program built, by its sha256, as a new `.docx`
  in the folder. Its path carries Graph's
  `@microsoft.graph.conflictBehavior=fail`, so it never replaces a file.

Reading and writing a document's text are is_docx_tools programs that run on
those files. The model chains them: `fetch_file` answers a hash that a
reading tool takes, and a writing tool answers a hash that `put_file` takes.
A `put_file` body names a built file, so there is no way to send on a
fetched one.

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
dart run is_share_point_file_tools:folder_rules <drive> <folder> <account> <files-served-from> <row>
```

prints what is_flight_rules needs for all three, from the same ids:
`givenTools` for a trajectory's makeup, and `rules`, four rows of the live
rules table covering any trajectory:

- `<row>-list`, a `MayFetch` of the listing;
- `<row>-fetch`, a `MayFetch` of `{name}.docx` that saves to a file
  (`savesToFile`) and keeps nothing;
- `<row>-redirect`, a `MayFollowRedirect` to `<files-served-from>`, the
  tenant's `https://<tenant>.sharepoint.com`. Graph answers a file's
  `content` with a 302 there, to a signed download fetched with no account.
  flight_rules lends this site to every fetch row covering the same
  trajectory that follows no redirect of its own, the listing included, so
  give the row the narrowest `where` that holds `fetch_file`;
- `<row>-put`, a `MayCreateFromBuiltFile` of `{name}.docx`, pinned to
  `conflictBehavior=fail`, keeping only the new file's `name`, `size` and
  `webUrl`. Graph's answer also carries a `downloadUrl` that needs no
  sign-in.

## Tests

`dart test` fakes the fetches, so it needs neither a tenant nor a network. The fake
carries out each fetch as the airlock would under a real is_flight_rules
rules table: a fetch no row grants never runs, and a granted one's answer
comes back as the row's `keeps` lets it through.
