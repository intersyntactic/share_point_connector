# Changelog

## 0.7.0

Breaking:

- The package is `is_share_point_file_tools`, in place of
  `is_share_point_reading`, which is retired with no re-export: it now
  writes files too. Its library is
  `package:is_share_point_file_tools/is_share_point_file_tools.dart`, in
  `packages/file_tools`.
- `read_docx`, `readDocxTool` and `wordTextGrant` are gone, with
  `readDocxByDefault` and `readDocxAtMost`. A document's text is read by an
  is_docx_tools program from a fetched file, never by a fetch.
- `DriveFolder` takes `filesServedFrom`, the tenant's https site that Graph
  redirects a file's download to.
- `bin/listing_rules` is `bin/folder_rules`. It takes the tenant's site
  and prints all three tools and four rows: the listing, the fetch to a
  file, the redirect and the create.
- On is_web_request_vocabulary ^0.14.0, is_flight_rules ^0.33.0,
  is_action_vocabulary ^0.4.1 and is_web_address_vocabulary ^0.4.5. A name
  holding `?` or `#` is now refused by both tools, since a server that
  decoded `%3F` first would start the query inside the name.

Added:

- `FileKind`, a kind of file the tools address, pinned to its extension:
  `wordDocument` (`.docx`) so far.
- `fetchFileTool` (`fetch_file`) and `fileFetchGrant`: a GET of
  `{name}.<extension>` in the folder, saved to a file named by its sha256,
  of at most `fileAtMost` bytes by default. The grant keeps nothing.
  `fileRedirect` is the redirect it needs, to `filesServedFrom`. A
  `MayFollowRedirect` row isn't tied to one grant: flight_rules lends its
  site to every fetch row covering the same trajectory that follows no
  redirect of its own, so the row widens them all to that site.
- `putFileTool` (`put_file`) and `fileCreateGrant`: a PUT of a built file
  by its sha256 to `{name}.<extension>`, carrying
  `@microsoft.graph.conflictBehavior=fail` so a file is never replaced,
  keeping only the new file's `name`, `size` and `webUrl`.

## 0.6.0

Breaking:

- The package is `is_share_point_reading`, in place of
  `is_share_point_module`, which is retired with no re-export. Its library
  is `package:is_share_point_reading/is_share_point_reading.dart`. It is the
  acting half of share_point_connector, a pub workspace, in
  `packages/reading`.
- `grantToFetch` is gone. Each tool has its own grant, since a grant carries
  one rule for what of a response comes back: `listingGrant` keeps only the
  listing's shown fields (a folder's `folder` facet only as `childCount`)
  and whether Graph has more pages, as `@morePages`; `fileGrant` keeps a
  file's body whole.
- `FolderListing.fromGraph` reads a listing as `listingGrant` keeps it:
  `@morePages`, true or false, in place of `@odata.nextLink`.
- `list_folder` shows half a surrogate pair or a noncharacter in a file's
  name as U+FFFD.
- `list_folder`'s description says `@morePages` is true when the folder has
  more items than shown.
- The tools are is_tool_call_handler `ToolHandler`s: each fetch is a
  `FetchAction`, and `reply` takes a `CarriesOutActions`. A body too large
  to record is an error saying so.
- `listingTool` proposes the `fetch` action, by is_tool_definition_vocabulary's
  `ActionName`; the wire is unchanged.
- `SignIn` is `Account` (is_account_vocabulary, in place of
  is_sign_in_vocabulary): `DriveFolder.signIn` is `account`, and its grants
  go as `GoesAsAccount`. On the wire, the `fetch` action `list_folder`
  proposes carries `account` in place of `signIn`. `listing_rules` takes
  `<account>`.
- On the checked_json 0.7 generation for r4: checked_json ^0.7.6,
  is_account_vocabulary ^0.2.0, is_flight_rules ^0.32.0,
  is_tool_call_handler ^0.5.0 (is_tool's successor), is_action_vocabulary
  ^0.4.0, is_tool_definition_vocabulary ^0.13.1, is_web_request_vocabulary
  ^0.13.0, is_docx_module ^0.2.0 and is_node_vocabulary ^0.1.0 (in place
  of is_shapes), with Dart ^3.14.0. is_airlock_api is no longer a
  dependency.

`listing_rules` prints a new row: the listing grant now carries its `keeps`,
and goes as `{"kind": "account", "account": …}`.

## 0.5.0

Breaking:

- `DocumentName` is `NameInFolder`, since a listing's names are folders' as
  well as files'; `DocumentPassage` is `DocxPassage`. Their files are
  `name_in_folder.dart` and `folder_tools.dart`.
- On is_docx_module ^0.1.0, is_documents_module's new name, in place of
  is_documents_module ^0.12.0.

`listing_rules` prints the same bytes as 0.4.0.

## 0.4.0

Breaking:

- `read_document` is `read_docx`, which says what it reads: a Word `.docx`.
  Its Dart names follow: `readDocxSpec`, `ReadDocxCall`, `readDocx`,
  `readDocxByDefault` and `readDocxAtMost`.
- `list_documents` is `list_folder`, since it lists all of a folder, not
  only its documents: `listFolderName`, `listFolderSpec` and `listFolder`.
- is_airlock_api ^0.39.0, is_tool ^0.25.0 and is_documents_module ^0.12.0
  (is_document_part_vocabulary 0.5.0 underneath), as the checked_json 0.6
  window now pins them.

A trajectory's makeup that names either tool needs the new name.
`listing_rules` prints the tool's new name in `givenTools`; its `rules` row
is byte-identical to 0.3.0's.

## 0.3.0

Dependency moves only, onto the checked_json 0.6 window's second pin list:
is_airlock_api ^0.38.0, is_tool ^0.24.0, is_flight_rules ^0.24.0,
is_tool_expression_vocabulary ^0.2.1, and is_conversation_vocabulary
^0.9.0 for the tests. A minor release because each of those is a new minor.
No API change, and `listing_rules` prints the same bytes as 0.2.0.

## 0.2.0

Breaking: on checked_json ^0.6.0, with the packages released on it:
is_airlock_api ^0.37.0, is_tool ^0.23.0, is_flight_rules ^0.23.0,
is_tool_definition_vocabulary ^0.11.0, is_documents_module ^0.11.0,
is_web_request_vocabulary ^0.7.0, is_web_address_vocabulary ^0.3.0 and
is_sign_in_vocabulary ^0.1.4.

- `listingTool` proposes the airlock's `fetch` program with a TEL record
  of its input, so its steps are `["propose", "fetch", {"recordOf": …}]`.
  The old `["propose", "fetch", origin, path, sign-in]` steps are no longer
  read: a trajectory's `givenTools` from 0.1.0 must be printed again by
  `listing_rules`.
- A body the driver did not keep (`BodyNotKept`) is an error for both
  tools, and a redirect not followed says whether the hop was refused, and
  to which site, or could not be followed at all.
- A refusal of a call's input or of Graph's listing names the whole path
  (`value[0].lastModifiedDateTime`), as `JsonFieldException.path`.
- Depends on checked_json, is_tool_expression_vocabulary and
  is_web_address_vocabulary directly, since is_airlock_api and
  is_tool_definition_vocabulary no longer re-export what it uses.
- is_sign_in_vocabulary 0.1.4: a refused sign-in no longer repeats the
  refused value in its `FormatException`.
- The listing's comment and README name `downloadUrlNoAuth` beside
  `downloadUrl` as what a `$select` keeps out.

## 0.1.0

- First release. `GraphId`, `DriveFolder`, `FolderListing`, `DocumentName`,
  the `list_documents` and `read_document` tools and `bin/listing_rules`,
  moved from is_documents_module with their history, as they are in its
  0.9.0: on is_airlock_api 0.32, is_tool 0.21 and is_flight_rules 0.21, where a redirect
  from Graph's `/content` is followed only under a mission's
  `followRedirect` row. They read Word text through is_documents_module,
  which no longer holds them from its 0.10.0.
