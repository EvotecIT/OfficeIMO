# OfficeIMO.BrowserData

`OfficeIMO.BrowserData` reads, converts, backs up and restores the bookmarks of Chrome, Edge, Brave, Opera, Vivaldi and other Chromium browsers, Firefox and Safari. It also reads and exports their history and download lists, and lists the extensions and a few settings of Chromium browsers and Firefox. It is made for moving people to a new PC or browser and for reports. It needs no browser, COM or network access.

## Install

```shell
dotnet add package OfficeIMO.BrowserData
```

## Convert a bookmark file

```csharp
using OfficeIMO;
using OfficeIMO.BrowserData;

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
| Netscape bookmark HTML | Yes | Yes | What every browser exports and imports. Exports of Chrome, Edge, Firefox and Safari are recognized. Dates are stored in whole seconds. A file that names another encoding but is valid UTF-8 is read as UTF-8 with a warning; `BrowserBookmarksLoadOptions.Encoding` overrides that. |
| Chromium `Bookmarks` JSON | Yes | Yes | Ids and fields this library doesn't know stay. The browser's checksum is recalculated. |
| Firefox backup, `.json` and `.jsonlz4` | Yes | Yes | Holds everything the model has, tags and keywords included. Firefox itself shows neither descriptions nor other names for its top folders. |
| Safari `Bookmarks.plist`, binary and XML | Yes | No | Write HTML and import it in Safari. |
| CSV | No | Yes | One row per bookmark. Text that starts like a formula gets a leading apostrophe. |
| Markdown | No | Yes | Nested list. Only web addresses become links; `javascript:` and `data:` are shown as code. |
| OPML | No | Yes | Nested outline with `link` items. |

A `.json` file is written in the Chromium format when the bookmarks came from one, and in the Firefox format otherwise. Set `BrowserBookmarksSaveOptions.Format` to choose.

`GetBookmarks` lists every bookmark, and `FolderPath` says which folder it is in. `Merge` adds what the target doesn't have yet. Folders match by name and place, bookmarks by address. Two addresses are the same when they differ only in the case of the scheme and host, a default port, or a missing `/` after the host.

## Profiles

You name the folder. Nothing looks for profiles on its own, and `GetDefaultFolder` only returns the documented path.

```csharp
string folder = BrowserProfile.GetDefaultFolder(BrowserKind.Edge)!;
foreach (BrowserProfile profile in BrowserProfile.Find(folder))
    Console.WriteLine($"{profile.Browser} {profile.BrowserVersion}: {profile.Name}{(profile.IsDefault ? " (default)" : "")}");
```

`Find` takes a browser's data folder or one profile folder. Account names and email addresses are never read into the model. A profile that is named after an email address shows its folder name instead.

Opera GX and other Chromium browsers are read when you pass their folder to `Find`. They are listed as `BrowserKind.Chromium`, and `GetDefaultFolder` doesn't know where they keep their data. A copied folder is also listed as `BrowserKind.Chromium` when its path no longer has the browser's own folder names.

- **Chrome, Edge, Brave, Opera, Vivaldi, Chromium:** the profile's `Bookmarks` file, and the signed-in account's `AccountBookmarks` where the browser has one. Reading works while the browser runs. Bookmarks that exist only in the browser's encrypted file can't be read; export them to HTML in the browser.
- **Firefox:** the current bookmarks in `places.sqlite`, with tags, keywords and separators. Firefox on Windows locks this file while it runs. When it can't be read, you get the newest of the backups Firefox makes in `bookmarkbackups`, which can be some days old. The report gives its date and the reason.
- **Safari:** macOS lets an app read Safari's folder only with Full Disk Access.

## History and downloads

```csharp
using BrowserHistory history = profile.LoadHistory(new BrowserHistoryLoadOptions {
    Since = DateTimeOffset.Now.AddDays(-30),
    Hosts = { "example.com" },
    RemoveQueryStrings = true
});

foreach (BrowserVisit visit in history.GetVisits()) Console.WriteLine($"{visit.Time:u} {visit.Title} {visit.Url}");
foreach (BrowserSiteVisits site in history.GetTopSites(10)) Console.WriteLine($"{site.Host}: {site.VisitCount}");
foreach (BrowserDailyVisits day in history.GetDailyVisits()) Console.WriteLine($"{day.Date:d}: {day.VisitCount}");

history.SaveVisits("history.html");
history.SaveDownloads("downloads.csv");
```

Visits and downloads export to CSV, JSON or HTML. The file extension picks the format.

**History is private.** Get the consent of the person it belongs to. Addresses can hold search terms and links that sign their owner in. `RemoveQueryStrings` takes the query string, the fragment, and a user name and password out of every address, also those of source pages. The path and the page title stay, so search terms and tokens in them remain. Exports aren't encrypted.

`GetVisits` and `GetDownloads` read one entry at a time in the order the browser stored them, so a long history needs little memory. `history.Diagnostics` then says what the reading left out, such as visits whose page the browser no longer knows. The library works on a temporary copy that only the current user can read, and deletes it on `Dispose`. The profile isn't changed, and a running browser can go on writing. When the copy might mix two moments, the library tries again a few times and then asks for the browser to be closed.

| | Chromium browsers | Firefox | Safari |
| --- | --- | --- | --- |
| File | `History` | `places.sqlite` | `History.db`, `Downloads.plist` |
| Time, address, title, visit count | Yes | Yes | Yes |
| Kind of visit, such as typed or link | Yes | Yes | No |
| Address typed or picked in the address bar | Yes | Yes | No |
| Page a visit came from | Yes | Yes | Redirects only |
| Time spent on the page | Yes | No | No |
| Came from another device | Yes | No | Yes |
| Downloads | All in the browser's list | The last of each address | Those still in the list |
| Page a download was started from | Yes | Yes | No |
| MIME type of a download | Yes | No | No |
| While the browser runs | Yes | Not on Windows | Yes |

Browsers forget visits after some time, Chromium browsers after about 90 days. Anything the browser deleted is not looked for. Downloads list names, addresses, source pages, types, sizes and times; the files themselves aren't touched.

`SourceUrl` is the page a visit or download came from. It is null when unknown and an empty text when the browser stored that there was none, as for a typed address. JSON exports and backups keep that difference by leaving out what is unknown; in CSV and HTML both are empty. `IsTyped` and `MimeType` are null when unknown. With `Hosts`, a source page on another site isn't shown and `SourceUrl` is null.

`GetTopSites`, `GetDailyVisits` and the overview in an HTML export leave out visits with `IsHidden`, such as redirects and frames. For Excel, add `OfficeIMO.Excel` and pass the entries to a table:

```csharp
using ExcelDocument workbook = ExcelDocument.Create();
workbook.AddSheet("History").AddTable(history.GetVisits());
workbook.AddSheet("Sites").AddTable(history.GetTopSites());
workbook.Save("history.xlsx");
```

## Extensions

```csharp
using OfficeIMO.BrowserData;

BrowserProfile profile = BrowserProfile.Find(BrowserProfile.GetDefaultFolder(BrowserKind.Edge)!).First(item => item.IsDefault);
foreach (BrowserExtensionInfo extension in profile.LoadExtensions().Extensions) {
    if (extension.Source == BrowserExtensionSource.BuiltIn) continue;
    Console.WriteLine($"{extension.Name ?? extension.Id} {extension.Version}: {extension.Source}{(extension.IsEnabled == false ? ", off" : "")}");
    if (extension.CanAccessAllSites == true) Console.WriteLine("  can read and change every website");
}
```

The list has extensions, themes, and in Firefox dictionaries and language packs. A value that isn't stored is null.

| | Chromium browsers | Firefox | Safari |
| --- | --- | --- | --- |
| File | `Secure Preferences`, `Preferences` | `extensions.json` | Not available |
| Name, description, version | Yes, not for unpacked folders | Yes | |
| On or off, and why it is off | Yes | Yes | |
| Permissions | Those in effect | Those given at the installation and those it can ask for | |
| Sites | Those in effect, also after the user limited them | Those the extension asks for | |
| Installed and updated | Yes | Yes | |
| Source: store, policy, other program, built in | Yes | Yes | |
| Source: unpacked folder | Yes | Firefox doesn't keep these | |
| Store page | Chrome Web Store, Edge Add-ons | addons.mozilla.org | |

- `Source` is `Unknown` when the profile doesn't say, for example after an installation from a file or from Opera's own store. `OtherProgram` can also mean that the browser's or PC's maker installed it.
- `StoreUrl` is only given when the browser stored that the extension comes from there. The page isn't opened and may be gone.
- A wide access or an unusual source is a reason to look, not proof of a bad extension. Password managers and ad blockers need every website.
- `CanAccessAllSites` is null when the answer isn't certain, and a diagnostic says when a part of the list couldn't be read. It is never `false` only because something is missing.
- `IsEnabled` is null when a value that decides it is damaged or not one this library knows, and a diagnostic says so.
- An unpacked extension's folder is only named in `UnpackedFolder`, never read. The path often contains the user's name.
- macOS documents no file with Safari's extensions, so `LoadExtensions` throws `NotSupportedException` instead of returning an empty list.

## Settings

```csharp
using OfficeIMO.BrowserData;

BrowserProfile profile = BrowserProfile.Find(BrowserProfile.GetDefaultFolder(BrowserKind.Firefox)!).First(item => item.IsDefault);
BrowserSettingsInfo settings = profile.LoadSettings(new BrowserSettingsLoadOptions { RemoveQueryStrings = true });
Console.WriteLine($"Search engine: {settings.SearchEngine ?? "not stored"}");
Console.WriteLine($"Safe Browsing: {settings.IsSafeBrowsingOn?.ToString() ?? "not stored"}");
```

These settings are read, and no others:

| Property | Chromium browsers | Firefox |
| --- | --- | --- |
| `HomePages`, `IsHomePageNewTab` | Yes | Yes, without `IsHomePageNewTab` |
| `Startup`, `StartupPages` | Yes | `Startup`; it opens the home pages |
| `SearchEngine` | After a choice was made | Once Firefox has written its list of engines |
| `DownloadFolder`, `AsksWhereToSave` | Yes | Yes |
| `DisplayLanguage` | When `Find` was given the data folder | Yes |
| `PageLanguages` | Yes | Yes |
| `SavesPasswords`, `SavesFormData` | Yes | Yes |
| `IsSyncOn` | True or null | Yes |
| `IsSafeBrowsingOn` | Yes, always null for Edge | Yes |

**Null means that the profile doesn't store the setting.** Usually nobody changed it, and the browser uses its default, which isn't guessed here. Firefox also removes a value that is set back to its default, so `IsSafeBrowsingOn` is normally null while Safe Browsing is on, and `false` after it was turned off. Settings that a company policy or an extension forces aren't stored as the profile's own, so the browser can behave differently from what you read. Edge protects with SmartScreen, which isn't read.

Null can also mean that the stored value is damaged, which a diagnostic says, or that it doesn't give a clear answer: `IsSyncOn` stays null for a Chromium profile that stores sync as not set up, because an account can still sync.

A user name and password in front of the host are taken out of a home or startup page. An `@` that could belong to a password anywhere else, for example behind a port, in an address inside the query string or in one without `https://`, takes the query string or the whole address with it, and a diagnostic says so. `https://example.com/@user` stays as it is. The rest of an address is returned as stored, so its path, query string or fragment can still hold a password or an access token, as in `?password=x`. `RemoveQueryStrings` takes the query string and the fragment out too, but not the path. `DownloadFolder` often contains the user's name. Safari keeps its settings outside the folder you name, so `LoadSettings` throws `NotSupportedException`.

A running browser can take some seconds to write a change to its files. Neither list is part of a backup, and neither can be put back into a browser.

## Back up

```csharp
BrowserBackup backup = BrowserBackup.Create(BrowserProfile.Find(folder), "browser-backup.zip");
foreach (OfficeDiagnostic diagnostic in backup.Diagnostics) Console.WriteLine(diagnostic.Message);
```

**A backup isn't encrypted and holds private data.** Anyone who can open the file sees which sites its owner bookmarked. Keep it where only they can read it, and delete it after the move. On Linux and macOS the file is readable only by the user who made it.

History isn't included unless you ask for it with `BrowserBackupOptions.History`, which takes the same filters:

```csharp
BrowserBackup.Create(profiles, "browser-backup.zip", new BrowserBackupOptions {
    History = new BrowserHistoryLoadOptions { RemoveQueryStrings = true }
});
```

The ZIP holds:

```text
manifest.json
profiles/1/bookmarks.json      every bookmark, as a Firefox backup
profiles/1/bookmarks.html      the same for the import of any browser
profiles/1/original/Bookmarks  the browser's own file, without its sync data
profiles/1/history/*.jsonl     visits and downloads, one JSON object per line, only when asked for
```

`manifest.json` has these fields:

| Field | Content |
| --- | --- |
| `format`, `version` | `officeimo-browser-backup` and `1`. A backup with a newer version is refused. |
| `created` | Time of the backup in UTC. |
| `profiles` | `browser`, `browserVersion`, `name`, `folder` (name only), `hasBookmarks`, `bookmarkCount`, the paths in `bookmarks`, `html` and `originals`, and `history` with `visits`, `visitCount`, `downloads` and `downloadCount` when it was asked for. |
| `files` | `path`, `length`, `sha256` and `modified` of every other file. |
| `findings` | What the backup is missing, with `code`, `message`, `location` and `loss`. |

`Create` opens the finished archive and checks every file before it reports success. `Load` does the same, and refuses a backup with changed, missing or additional files or with paths that lead out of it. A profile that can't be read is left out and named in `Diagnostics`; `LossPolicy = OfficeLossPolicy.Fail` stops the backup instead. When only the bookmarks can't be read but the history can, the backup has the history alone: `hasBookmarks` is `false`, `BrowserBackupProfile.HasBookmarks` too, and `LoadBookmarks` refuses. An empty set always means that the profile had no bookmarks. `IncludeOriginalFiles = false` leaves the browsers' own files out. They are also left out when they can't be separated from other data, as Firefox's database and Safari's file with sync data. A backup without them reports the fields only the browser's own file holds, and `OfficeLossPolicy.Fail` refuses it.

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

`Merge` adds what the profile doesn't have. `Replace` leaves only the given bookmarks, except for those a Chromium browser keeps in `AccountBookmarks` for the signed-in account, which always stay. The source can come from any browser or file. Replacing with an empty set removes everything, and the plan says so.

`Apply` refuses a plan when any file it was made from has changed since, also when there was nothing to do. Plan the restore again then.

**Chromium browsers'** profiles are written directly:

- The browser must be closed. A profile in use is refused.
- The previous file stays in the profile as `Bookmarks.officeimo-<time>`, without its sync data. The new one is written beside it and swapped in, and a failure puts the previous state back. If the browser saves its bookmarks at that moment, its file stays and the restore is refused.
- Newer versions keep an encrypted copy in `EncryptedBookmarks2` and prefer it over a changed `Bookmarks` file. The restore renames that copy to `EncryptedBookmarks2.officeimo-<time>` and never opens it. The browser makes a new one when it starts.
- When `EncryptedBookmarks2` is more than five minutes newer than `Bookmarks`, or there is no `Bookmarks` file beside it, the profile isn't changed and you get an import file with all given bookmarks instead. An encrypted copy of only the signed-in account's bookmarks doesn't count.
- The bookmarks menu and reading list become folders in Other bookmarks. Separators, tags, keywords and descriptions are dropped and reported. The browser's top folders keep their own dates. The plan mentions that as information, not as a loss, so it doesn't stop a restore with `OfficeLossPolicy.Fail`. Additional fields that were set on the source's top folders are reported as lost.

**Firefox and Safari** profiles are never changed, because Firefox keeps live bookmarks in a database and macOS protects Safari's. The restore writes `ImportFilePath` and `NextStep` says how to import it. `Merge` makes an HTML file with the bookmarks that are missing. When Firefox's current bookmarks can't be read, the file has all given bookmarks, because an older backup can still list one that was deleted since. Those Firefox already has can then end up twice, and the plan says so. `Replace` makes a Firefox backup (`.jsonlz4` or `.json`) whose restore deletes the bookmarks Firefox has.

An HTML import only ever adds. Keep the browser's bookmarks when you import a `Merge` file, because the file may not have them. To replace bookmarks through HTML, as in Safari, make the file with `Replace`, export the browser's bookmarks as a backup, and only then delete them and import the file.

**Sync** can bring removed bookmarks back, remove restored ones, or copy the result to all other devices of the account. Pause it in the browser before a `Replace`. The plan always mentions this, and says so when the profile shows signs of sync.

## PowerShell

[PSWriteOffice](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/README.MD) has the same features as commands:

```powershell
# On the old PC
Get-OfficeBrowserProfile -Browser Edge | Backup-OfficeBrowserProfile -Path .\old-pc.zip

# On the new PC, with Edge closed
$target = Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault
Get-OfficeBrowserProfile -Path .\old-pc.zip | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark |
    Restore-OfficeBrowserBookmark -Profile $target
```

## What isn't supported

History and downloads can't be put back into a browser. `BrowserBackupProfile.LoadHistory` reads and exports them from a backup.

Extensions and settings can be listed but not backed up, changed or restored. Chromium browsers tie their settings to the machine with a signature, so a copied file would be rejected.

## What it never reads

The package never returns, copies or exports passwords, cookies, form data, payment cards, sessions and open tabs, sign-in or sync tokens, or encryption keys. It never opens the browsers' files and databases for them, nor the data that extensions stored.

The browsers' settings files (`Preferences`, `Secure Preferences`, `Local State`, `prefs.js`, `extensions.json` and `search.json.mozlz4`) hold account names, tokens, device ids and site data beside the settings. `LoadExtensions` and `LoadSettings` have to load such a file, but take only the fields described above out of it. Nothing else gets into a result, a diagnostic or an error message. Sync is only on, off or unknown, never for which account.

Bookmarks keep their addresses as the browser stored them, and so does history without `RemoveQueryStrings`. Such an address can contain a user name and password that somebody put into a link.

Backups use a fixed list of allowed files, never "everything except".

Chrome's own reading list and Edge workspaces aren't part of the bookmarks and aren't read. Bookmarks a Chromium browser keeps in an additional folder of its file are reported and stay in that file.

## Checked browsers

| Browser | How it was checked |
| --- | --- |
| Chrome 159.0.8154.113 on Windows | Bookmarks merged and replaced in new, empty profiles, also with its encrypted bookmark storage turned on. The browser showed them, kept them after a change and a restart, and its own file was read back. Typed, linked, redirected and reloaded visits and two downloads read while it ran and after it closed. |
| Edge 159.0.4402.78 on Windows | Bookmarks merged and replaced in new, empty profiles with an earlier version of the restore, before it checked again that the profile is unchanged. The encrypted storage options weren't tried. History wasn't checked. |
| Brave, Opera, Vivaldi and other Chromium browsers | Not started. They use the same file format. |
| Firefox | Not started. Tested with files made from its documented backup and HTML formats, and with databases that have its tables. |
| Safari | Not started. Tested with property lists and HTML made from the documented format, and with a database that has its tables. |

Extensions and settings were compared in new, empty profiles of test builds, which can differ from the released browsers. Chrome, Edge, Brave, Opera and Vivaldi themselves weren't checked.

| Test build on Windows | What matched | Not checked |
| --- | --- | --- |
| Chromium 153.0.8010.12 | Two unpacked extensions, one turned off and one with limited site access. All settings except sync, both at their defaults and after a change, while it ran and after it closed. Its built-in parts were listed as `BuiltIn`. | Extensions installed from a store, by a policy or by another program, and sync that is turned on. |
| Firefox 155.0 | Built-in extensions and themes, also after a change of theme. All settings except sync, both at their defaults and after a change, while it ran and after it closed. A temporary extension isn't stored and isn't listed. | Extensions installed from the store, by a policy or by another program, because the build refuses unsigned ones, and sync that is turned on. |

What wasn't checked there is tested with made-up profiles whose fields come from the public source of Chromium and Firefox.

## Limits

Bookmark files are untrusted input. By default a file can have 64 MiB, folders nested 90 levels deep and 500,000 items. A compressed Firefox backup counts with its unpacked size. A backup can have 512 MiB, 1 GiB unpacked and 10,000 files. A history database can have 1 GiB, together with its log. A settings file can have 64 MiB, and a profile 10,000 extensions. Change the limits in `BrowserBookmarksLoadOptions`, `BrowserBackupLoadOptions`, `BrowserHistoryLoadOptions`, `BrowserExtensionsLoadOptions` and `BrowserSettingsLoadOptions`. An extension's manifest or translation can have 4 MiB; a larger one is reported and its name is missing. Addresses are kept as text, escaped in every output and never opened. Event handlers and styles in bookmark HTML aren't written back.

## Dependency footprint

- **External:** None.
- **OfficeIMO:** `OfficeIMO.Core`, `OfficeIMO.Archives`, `OfficeIMO.Csv`, `OfficeIMO.Json` and `OfficeIMO.Opml`.

Targets: `netstandard2.0`, `net10.0` and `net472` on Windows. See the [complete OfficeIMO package map](https://github.com/EvotecIT/OfficeIMO/blob/master/README.md) for related formats.
