---
title: "Move Browser Bookmarks and History"
description: "Move bookmarks to a new PC or browser, export bookmarks and history, and back up browser profiles with PowerShell."
layout: docs
---

PSWriteOffice reads, converts, backs up and restores the bookmarks of Chrome, Edge, Brave, Opera, Vivaldi and other Chromium browsers, Firefox and Safari. It also reads and exports their history and download lists. The browsers aren't automated, and nothing is sent anywhere.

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

**These commands never read passwords, cookies, form data, payment cards, open tabs, sign-in tokens or encryption keys.** Bookmarks and history are private too: a backup or export isn't encrypted, so keep it where only its owner can read it, and get their consent before you read their history.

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

The restore adds what the profile doesn't have and asks before it writes. `-Mode Replace` also removes the other bookmarks of a Chromium profile, except those the browser keeps for a signed-in account. `-PlanOnly` returns the lists of added and removed items. The browser's previous file stays in the profile; `KeptFiles` in the result has its path. Browser sync can undo a restore or copy it to other devices, so pause sync before `-Mode Replace`.

Firefox and Safari profiles are never changed. The command makes a file, and `NextStep` says how to import it:

```powershell
$target = Get-OfficeBrowserProfile -Browser Firefox | Where-Object IsDefault
$result = $saved | Restore-OfficeBrowserBookmark -Profile $target -ImportFilePath .\firefox-import.html
$result.NextStep
```

An HTML import only ever adds. To replace the bookmarks in Firefox, use `-Mode Replace` with an `-ImportFilePath` that ends in `.jsonlz4`. In Safari, delete the old bookmarks first.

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

`-View` shows `Visits`, `Downloads`, `Sites` or `Days`, and `-HostName` keeps one or more sites. Addresses can hold search terms and links that sign their owner in; `-RemoveQueryStrings` removes the query string, the fragment, and a user name and password. Paths and page titles stay, so search terms and tokens in them remain. Chromium browsers may keep running. Firefox on Windows must be closed. History can be kept in a backup with `Backup-OfficeBrowserProfile -IncludeHistory`, but it can't be put back into a browser.

## Known limits

- Bookmarks a Chromium browser keeps only in its encrypted file can't be read. Export them to HTML in the browser.
- While Firefox runs on Windows, its newest automatic backup is read. A warning gives the date.
- On macOS, reading Safari needs Full Disk Access for the terminal.
- Restoring was checked in Chrome and Edge on Windows. The other browsers were tested with files in their documented formats.

The [OfficeIMO.BrowserData package](https://github.com/EvotecIT/OfficeIMO/blob/master/Sources/OfficeIMO.BrowserData/README.md) describes the formats, the backup file and every limit.
