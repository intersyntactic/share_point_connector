# share_point_connector

SharePoint's connector. It has no relay, since nothing reaches it from
outside, and one package:

- [`packages/reading`](packages/reading): `is_share_point_reading`, a
  Microsoft 365 folder listed and its files read through Microsoft Graph as
  tools, with the grants that let them fetch exactly those.

A pub workspace: run `dart pub get` at the root, and `dart test` in a
package.
