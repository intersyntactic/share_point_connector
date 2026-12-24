# share_point_connector

SharePoint's connector. It has no relay, since nothing reaches it from
outside, and one package:

- [`packages/file_tools`](packages/file_tools): `is_share_point_file_tools`, a
  Microsoft 365 folder's files listed, fetched and created through Microsoft
  Graph as tools, with the grants that let them reach exactly those.

A pub workspace: run `dart pub get` at the root, and `dart test` in a
package.
