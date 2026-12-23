# is_share_point_reading

The acting half of SharePoint's connector
([share_point_connector](https://github.com/intersyntactic/share_point_connector)),
which has no relay: nothing reaches it from outside. Every request it makes
is an action the airlock decides, outbound to Microsoft Graph.

The tools for one Microsoft 365 folder, each sent as data, with the
grant that lets it fetch exactly what it needs and nothing else. A folder
can be in a SharePoint library or in OneDrive, which is SharePoint
underneath. A tool here is an is_tool_definition_vocabulary
`OneActionTool`: its one action is proposed for the flight director to
decide, and nothing in this package fetches or runs anything.

So far that is `list_folder`. Reading and writing Word documents come next,
as tools of the same kind, with the document's text read and built by the
web request driver rather than by code here.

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
covering any trajectory.

## Tests

`dart test` fakes the fetches, so it needs neither a tenant nor a network. The fake
carries out each fetch as the airlock would under a real is_flight_rules
rules table: a fetch no row grants never runs, and a granted one's answer
comes back as the row's `keeps` lets it through.
