# OfficeIMO.Browser

`OfficeIMO.Browser` reads, converts, backs up and restores the bookmarks of Chrome, Edge, Brave and other Chromium browsers, Firefox and Safari. It is made for moving people to a new PC or browser and for reports. It needs no browser, COM or network access.

## Install

```shell
dotnet add package OfficeIMO.Browser
```

## Convert a bookmark file

```csharp
using OfficeIMO;
using OfficeIMO.Browser;

using BrowserBookmarks bookmarks = BrowserBookmarks.Load("bookmarks.html");
bookmarks.Toolbar.AddBookmark("Example", "https://example.com/");

foreach (BrowserBookmarkDuplicate duplicate in bookmarks.FindDuplicates())
    Console.WriteLine($"{duplicate.Url}: {duplicate.Bookmarks.Count}");

OfficeConversionReport report = bookmarks.Save("bookmarks.csv");
foreach (OfficeDiagnostic diagnostic in report.Diagnostics) Console.WriteLine(diagnostic.Message);
```

The report names what the target can't hold, with the number of items and an example. That includes dates and fields of folders, so a conversion from a browser's own file often reports some. `LossPolicy = OfficeLossPolicy.Fail` refuses such a save instead.

| Format | Read | Write | Notes |
| --- | --- | --- | --- |
| Netscape bookmark HTML | Yes | Yes | What every browser exports and imports. Exports of Chrome, Edge, Firefox and Safari are recognized. Dates are stored in whole seconds. |
| Chromium `Bookmarks` JSON | Yes | Yes | Ids and fields this library doesn't know stay. The browser's checksum is recalculated. |
| Firefox backup, `.json` and `.jsonlz4` | Yes | Yes | Holds everything the model has, tags and keywords included. Firefox itself shows neither descriptions nor other names for its top folders. |
| Safari `Bookmarks.plist`, binary and XML | Yes | No | Write HTML and import it in Safari. |
| CSV | No | Yes | One row per bookmark. Text that starts like a formula gets a leading apostrophe. |
| Markdown | No | Yes | Nested list. Only web addresses become links; `javascript:` and `data:` are shown as code. |
| OPML | No | Yes | Nested outline with `link` items. |

A `.json` file is written in the Chromium format when the bookmarks came from one, and in the Firefox format otherwise. Set `BrowserBookmarksSaveOptions.Format` to choose.

`Merge` adds what the target doesn't have yet. Folders match by name and place, bookmarks by address. Two addresses are the same when they differ only in the case of the scheme and host, a default port, or a missing `/` after the host.

## Profiles

You name the folder. Nothing looks for profiles on its own, and `GetDefaultFolder` only returns the documented path.

```csharp
string folder = BrowserProfile.GetDefaultFolder(BrowserKind.Edge)!;
foreach (BrowserProfile profile in BrowserProfile.Find(folder))
    Console.WriteLine($"{profile.Browser} {profile.BrowserVersion}: {profile.Name}{(profile.IsDefault ? " (default)" : "")}");
```

`Find` takes a browser's data folder or one profile folder. Account names and email addresses are never read into the model. A profile that is named after an email address shows its folder name instead.

- **Chrome, Edge, Brave, Chromium:** the profile's `Bookmarks` file, and the signed-in account's `AccountBookmarks` where the browser has one. Reading works while the browser runs. Bookmarks that exist only in the browser's encrypted file can't be read; export them to HTML in the browser.
- **Firefox:** the newest of the backups Firefox makes in `bookmarkbackups`, which can be some days old. The report gives its date. For the current state, make a backup in Firefox and load that file.
- **Safari:** macOS lets an app read Safari's folder only with Full Disk Access.

## Back up

```csharp
BrowserBackup backup = BrowserBackup.Create(BrowserProfile.Find(folder), "browser-backup.zip");
foreach (OfficeDiagnostic diagnostic in backup.Diagnostics) Console.WriteLine(diagnostic.Message);
```

**A backup isn't encrypted and holds private data.** Anyone who can open the file sees which sites its owner bookmarked. Keep it where only they can read it, and delete it after the move. On Linux and macOS the file is readable only by the user who made it.

The ZIP holds:

```text
manifest.json
profiles/1/bookmarks.json      every bookmark, as a Firefox backup
profiles/1/bookmarks.html      the same for the import of any browser
profiles/1/original/Bookmarks  the browser's own file, without its sync data
```

`manifest.json` has these fields:

| Field | Content |
| --- | --- |
| `format`, `version` | `officeimo-browser-backup` and `1`. A backup with a newer version is refused. |
| `created` | Time of the backup in UTC. |
| `profiles` | `browser`, `browserVersion`, `name`, `folder` (name only), `bookmarkCount`, and the paths in `bookmarks`, `html` and `originals`. |
| `files` | `path`, `length`, `sha256` and `modified` of every other file. |
| `findings` | What the backup is missing, with `code`, `message`, `location` and `loss`. |

`Create` opens the finished archive and checks every file before it reports success. `Load` does the same, and refuses a backup with changed, missing or additional files or with paths that lead out of it. A profile that can't be read is left out and named in `Diagnostics`; `LossPolicy = OfficeLossPolicy.Fail` stops the backup instead. `IncludeOriginalFiles = false` leaves the browsers' own files out. They are also left out when they can't be separated from sync data, as in Safari. A backup without them reports the fields only the browser's own file holds, and `OfficeLossPolicy.Fail` refuses it.

## Restore

A restore is planned first. `PlanRestore` writes nothing.

```csharp
BrowserBookmarks saved = BrowserBackup.Load("browser-backup.zip").Profiles[0].LoadBookmarks();
BrowserProfile target = BrowserProfile.Find(folder).First(profile => profile.IsDefault);

BrowserRestorePlan plan = target.PlanRestore(saved, new BrowserRestoreOptions {
    Mode = BrowserRestoreMode.Merge,
    ImportFilePath = "import.html"
});
Console.WriteLine($"{plan.Method}: {plan.Changes.Added.Count} new, {plan.Changes.Removed.Count} removed");

BrowserRestoreReport result = plan.Apply();
Console.WriteLine(result.NextStep);
```

`Merge` adds what the profile doesn't have. `Replace` leaves only the given bookmarks, except for those a Chromium browser keeps in `AccountBookmarks` for the signed-in account, which always stay. The source can come from any browser or file.

`Apply` refuses a plan when any file it was made from has changed since, also when there was nothing to do. Plan the restore again then.

**Chrome, Edge, Brave and Chromium** profiles are written directly:

- The browser must be closed. A profile in use is refused.
- The previous file stays in the profile as `Bookmarks.officeimo-<time>`, without its sync data. The new one is written beside it and swapped in, and a failure puts the previous state back.
- Newer versions keep an encrypted copy in `EncryptedBookmarks2` and prefer it over a changed `Bookmarks` file. The restore renames that copy to `EncryptedBookmarks2.officeimo-<time>` and never opens it. The browser makes a new one when it starts.
- When only the encrypted file exists, or it is clearly newer than `Bookmarks`, the profile isn't changed and you get an import file with all given bookmarks instead.
- The bookmarks menu and reading list become folders in Other bookmarks. Separators, tags, keywords and descriptions are dropped and reported.

**Firefox and Safari** profiles are never changed, because Firefox keeps live bookmarks in a database and macOS protects Safari's. The restore writes `ImportFilePath` and `NextStep` says how to import it. For Safari the file has the bookmarks that are missing. For Firefox, `Merge` makes an HTML file with all given bookmarks, because an automatic backup can still list one that was deleted since. Those Firefox already has can end up twice, and the plan says so. `Replace` makes a Firefox backup (`.jsonlz4` or `.json`) whose restore deletes the bookmarks Firefox has. HTML import only ever adds.

**Sync** can bring removed bookmarks back, remove restored ones, or copy the result to all other devices of the account. Pause it in the browser before a `Replace`. The plan always mentions this, and says so when the profile shows signs of sync.

## What isn't supported

The package never reads, copies or exports passwords, cookies, form data, payment cards, sessions and open tabs, sign-in or sync tokens, encryption keys, settings, or extensions. Chromium browsers also tie their settings to the machine with a signature, so a copied file would be rejected. Backups use a fixed list of allowed files, never "everything except".

Chrome's own reading list and Edge workspaces aren't part of the bookmarks and aren't read. Bookmarks a Chromium browser keeps in an additional folder of its file are reported and stay in that file.

## Checked browsers

| Browser | How it was checked |
| --- | --- |
| Chrome 159.0.8154.113 on Windows | Bookmarks merged and replaced in new, empty profiles, also with its encrypted bookmark storage turned on. The browser showed them, kept them after a change and a restart, and its own file was read back. |
| Edge 159.0.4402.78 on Windows | Bookmarks merged and replaced in new, empty profiles with an earlier version of the restore, before it checked again that the profile is unchanged. The encrypted storage options weren't tried. |
| Brave and other Chromium browsers | Not started. They use the same file format. |
| Firefox | Not started. Tested with files made from its documented backup and HTML formats. |
| Safari | Not started. Tested with property lists and HTML made from the documented format. |

## Limits

Bookmark files are untrusted input. By default a file can have 64 MiB, folders nested 90 levels deep and 500,000 items. A compressed Firefox backup counts with its unpacked size. A backup can have 512 MiB, 1 GiB unpacked and 10,000 files. Change them in `BrowserBookmarksLoadOptions` and `BrowserBackupLoadOptions`. Addresses are kept as text, escaped in every output and never opened. Event handlers and styles in bookmark HTML aren't written back.

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.Core`, `OfficeIMO.Archives`, `OfficeIMO.Csv`, `OfficeIMO.Json` and `OfficeIMO.Opml`.

Targets: `netstandard2.0`, `net10.0` and `net472` on Windows. See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats.
