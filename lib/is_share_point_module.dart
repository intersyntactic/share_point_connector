/// Files in Microsoft 365 (SharePoint libraries, including OneDrive), read
/// through Microsoft Graph: a folder's listing and its Word documents' text,
/// as tools, with the grants that let them fetch exactly those and nothing
/// else.
///
/// The document formats themselves are is_documents_module's: this package
/// knows where files live and how to fetch them, never what is inside one.
library;

export 'src/drive_folder.dart';
export 'src/folder_listing.dart';
export 'src/folder_tools.dart';
export 'src/name_in_folder.dart';
