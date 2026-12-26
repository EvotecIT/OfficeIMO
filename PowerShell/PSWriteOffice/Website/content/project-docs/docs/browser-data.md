---
title: "Move Browser Bookmarks and History"
description: "Move bookmarks to a new PC or browser, export bookmarks and history, and back up browser profiles with PowerShell, without automating a browser."
layout: docs
---

PSWriteOffice reads, converts, backs up and restores the bookmarks of Chrome, Edge, Brave, Opera, Vivaldi and other Chromium browsers, Firefox and Safari. It also reads and exports their history and download lists, and lists the extensions and a few settings of Chromium browsers and Firefox. The browsers aren't automated, and nothing is sent anywhere.

| Command | What it does |
| --- | --- |
| `Get-OfficeBrowserProfile` | Lists the profiles of a browser, a folder or a backup file. |
| `Get-OfficeBrowserBookmark` | Reads the bookmarks of a file, a profile or a backup. |
| `Merge-OfficeBrowserBookmark` | Merges several sets of bookmarks into the first one. |
| `Export-OfficeBrowserBookmark` | Writes HTML, JSON, a Firefox backup, CSV, Markdown or OPML. |
| `Restore-OfficeBrowserBookmark` | Puts bookmarks into a Chromium profile, or makes the file Firefox or Safari imports. |
| `Backup-OfficeBrowserProfile` | Saves the bookmarks, and on request the history, of profiles in one ZIP file. |
| `Get-OfficeBrowserHistory` | Lists visits and downloads, or counts visits per site or day. |
| `Export-OfficeBrowserHistory` | Writes visits or downloads to CSV, JSON or HTML. |
| `Get-OfficeBrowserExtension` | Lists the extensions and themes of a profile. |
| `Get-OfficeBrowserSetting` | Reads a short, fixed list of settings of a profile. |

**These commands never read passwords, cookies, form data, payment cards, open tabs, sign-in tokens, encryption keys or what extensions stored.** Bookmarks and history are private too: a backup or export isn't encrypted, so keep it where only its owner can read it, and get their consent before you read their history.

## Move bookmarks to a new PC

On the old PC, back up the profiles. The browser may be running:

```powershell
Get-OfficeBrowserProfile -Browser Edge, Chrome | Backup-OfficeBrowserProfile -Path .\old-pc.zip
```

If the old PC no longer starts, name the folder on its disk instead. Wildcards find the folder of every user:

```powershell
Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data' |
    Backup-OfficeBrowserProfile -Path .\old-pc.zip
```

On the new PC, start the browser once so that it makes a profile, close it, and restore:

```powershell
$target = Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault
$saved = Get-OfficeBrowserProfile -Path .\old-pc.zip | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark

$saved | Restore-OfficeBrowserBookmark -Profile $target -WhatIf
$saved | Restore-OfficeBrowserBookmark -Profile $target
```

The restore adds what the profile doesn't have and asks before it writes. `-Mode Replace` also removes the other bookmarks of a Chromium profile, except those the browser keeps for a signed-in account. `-PlanOnly` returns the lists of added and removed items. Neither `-WhatIf` nor `-PlanOnly` needs `-ImportFilePath`. The browser's previous file stays in the profile; `KeptFiles` in the result has its path. Browser sync can undo a restore or copy it to other devices, so pause sync before `-Mode Replace`.

Firefox and Safari profiles are never changed. The command makes a file, and `NextStep` says how to import it:

```powershell
$target = Get-OfficeBrowserProfile -Browser Firefox | Where-Object IsDefault
$result = $saved | Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath .\firefox-import.html
$result.NextStep
```

Some Chromium profiles can't be written directly either: those whose local bookmarks have an encrypted copy (`EncryptedBookmarks2`) that is more than five minutes newer than the plain `Bookmarks` file, or that exist only as an encrypted copy. An encrypted copy of only the signed-in account's bookmarks doesn't count. The command then asks for `-ImportFilePath` and writes an HTML file in both modes. Import it in the browser's settings, as `NextStep` says.

**An HTML import only ever adds.** A file made with `-Mode Merge`, the default, may hold only the bookmarks the browser is missing, so keep the ones it has. To replace bookmarks:

- **Firefox:** use `-Mode Replace` with an `-ImportFilePath` that ends in `.jsonlz4`. Restoring that file in Firefox deletes the bookmarks it has, so make a backup in Firefox first.
- **Safari, and Chromium profiles that need an import file:** make the file with `-Mode Replace`, export the browser's bookmarks as a backup, and only then delete them and import the file.

The [recipe](https://github.com/EvotecIT/OfficeIMO/blob/master/PowerShell/PSWriteOffice/Examples/Workflows/Recipe-MoveBrowserBookmarks.ps1) runs the whole move with two made-up profiles.

## Convert and edit bookmark files

The file extension picks the format. Every browser imports the HTML file:

```powershell
Get-OfficeBrowserBookmark -Path .\Bookmarks | Export-OfficeBrowserBookmark -Path .\bookmarks.html
Get-OfficeBrowserBookmark -Path .\edge.html, .\chrome.html | Merge-OfficeBrowserBookmark | Export-OfficeBrowserBookmark -Path .\all.html
```

A warning names what the format can't hold. `-FailOnLoss` refuses such an export, and `-ReportVariable` keeps the details.

`Get-OfficeBrowserBookmark` returns an object you can change:

```powershell
$bookmarks = Get-OfficeBrowserBookmark -Path .\bookmarks.html
$bookmarks.GetBookmarks() | Select-Object FolderPath, Title, Url
$bookmarks.FindDuplicates()

$null = $bookmarks.Toolbar.AddFolder('Work').AddBookmark('Intranet', 'https://intranet.example.com/')
$bookmarks.GetBookmarks() | Where-Object Url -like '*old.example.com*' | ForEach-Object { $null = $_.Parent.Remove($_) }

$bookmarks | Export-OfficeBrowserBookmark -Path .\bookmarks.html
```

## Report on history and downloads

```powershell
$edge = Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault
$edge | Get-OfficeBrowserHistory -View Sites -Since (Get-Date).AddDays(-30) | Select-Object -First 10
$edge | Export-OfficeBrowserHistory -Path .\history.html -RemoveQueryStrings
$edge | Export-OfficeBrowserHistory -Path .\downloads.csv -Downloads
```

`-View` shows `Visits`, `Downloads`, `Sites` or `Days`, and `-HostName` keeps one or more sites. Visits have the page they came from in `SourceUrl` and say in `IsTyped` whether the address was typed; downloads have `SourceUrl` and `MimeType`. An unknown value is null, and a source page on a site that `-HostName` leaves out counts as unknown. Add `| Format-List` to see them, or export them. Addresses can hold search terms and links that sign their owner in; `-RemoveQueryStrings` removes the query string, the fragment, and a user name and password. Paths and page titles stay, so search terms and tokens in them remain. Chromium browsers may keep running. Firefox on Windows must be closed. History can be kept in a backup with `Backup-OfficeBrowserProfile -IncludeHistory`, but it can't be put back into a browser.

## List extensions and check settings

See what was added to each profile, and find extensions that are on, can read every website and came from neither a store nor a policy:

```powershell
$extensions = Get-OfficeBrowserProfile -Browser Edge, Chrome | Get-OfficeBrowserExtension | Where-Object Source -ne BuiltIn
$extensions
$extensions | Where-Object { $_.IsEnabled -and $_.CanAccessAllSites -and $_.Source -notin 'Store', 'Policy' } |
    Select-Object ProfileName, Name, Source, Permissions, Sites
```

`Source` says whether an extension came from a store, a company policy, another program or a folder, or is a part of the browser. `DisabledReasons` says why one is off. For a new PC, save the store pages:

```powershell
$extensions | Where-Object StoreUrl | Select-Object Browser, ProfileName, Name, StoreUrl | Export-Csv .\extensions.csv
```

The settings are the home page, what opens at the start, the search engine, the download folder, the languages, and whether saving passwords and forms, sync and Safe Browsing are on:

```powershell
Get-OfficeBrowserProfile -Browser Edge, Chrome, Firefox | Get-OfficeBrowserSetting -RemoveQueryStrings
```

An empty value means unknown. Usually the profile doesn't store the setting because it is at the browser's default, which isn't guessed. A stored value can also be damaged, which a warning says, or give no clear answer: sync in a Chromium browser is `True` or empty, because an account can sync although it isn't set up in the profile. Safe Browsing in Firefox, for example, is empty while it is on and `False` after it was turned off. What a company policy or an extension forces isn't in the profile, so the browser may behave differently. The download folder and the folder of an unpacked extension often contain the user's name. Neither list is part of a backup.

## Known limits

- Bookmarks a Chromium browser keeps only in its encrypted file can't be read. Export them to HTML in the browser.
- While Firefox runs on Windows, its newest automatic backup is read. A warning gives the date.
- On macOS, reading Safari needs Full Disk Access for the terminal.
- Safari's extensions and settings can't be read, and the command says so. Edge's SmartScreen isn't read.
- Extensions and settings were compared with test builds of Chromium and Firefox. Extensions from a store or a company policy were tested only with made-up profiles.
- Restoring was checked in Chrome and Edge on Windows. The other browsers were tested with files in their documented formats.

The [OfficeIMO.BrowserData package](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.BrowserData/README.md) describes the formats, the backup file and every limit.
