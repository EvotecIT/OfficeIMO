---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeBrowserBookmark
## SYNOPSIS
Reads bookmarks from a bookmark file, a browser profile or a backup.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeBrowserBookmark [-Path] <string[]> [-LoadOptions <BrowserBookmarksLoadOptions>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeBrowserBookmark -LiteralPath <string[]> [-LoadOptions <BrowserBookmarksLoadOptions>] [<CommonParameters>]
```

### Profile
```powershell
Get-OfficeBrowserBookmark -Profile <BrowserProfile> [-LoadOptions <BrowserBookmarksLoadOptions>] [<CommonParameters>]
```

### BackupProfile
```powershell
Get-OfficeBrowserBookmark -BackupProfile <BrowserBackupProfile> [-LoadOptions <BrowserBookmarksLoadOptions>] [<CommonParameters>]
```

## DESCRIPTION
Reads the HTML file every browser exports, the Bookmarks file of Chromium browsers, Firefox backups and Safari property lists.
The result is one set of bookmarks per source, with the top folders Toolbar, Menu, Other, Mobile and ReadingList. GetBookmarks()
lists all bookmarks with their folder. Edit the set with AddBookmark, AddFolder and Remove of a folder and with the properties of
a bookmark, then pass it to Export-OfficeBrowserBookmark or Restore-OfficeBrowserBookmark. The source isn't changed. What couldn't
be read is written as warnings.

## EXAMPLES

### EXAMPLE 1
```powershell
(Get-OfficeBrowserBookmark -Path ./bookmarks.html).GetBookmarks() | Select-Object FolderPath, Title, Url
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Get-OfficeBrowserBookmark |
                Export-OfficeBrowserBookmark -Path ./bookmarks.html
```


### EXAMPLE 3
```powershell
$bookmarks = Get-OfficeBrowserBookmark -Path ./bookmarks.html
$null = $bookmarks.Toolbar.AddFolder('Work').AddBookmark('Intranet', 'https://intranet.example.com/')
$bookmarks.GetBookmarks() | Where-Object Url -eq 'http://wiki.example.com/' | ForEach-Object { $_.Url = 'https://wiki.example.com/' }
$bookmarks.GetBookmarks() | Where-Object Url -like '*old.example.com*' | ForEach-Object { $null = $_.Parent.Remove($_) }
$bookmarks | Export-OfficeBrowserBookmark -Path ./bookmarks.html
```


## PARAMETERS

### -BackupProfile
Profile in a backup file, from Get-OfficeBrowserProfile.

```yaml
Type: BrowserBackupProfile
Parameter Sets: BackupProfile
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
Literal path of a bookmark file. Binds from FullName and PSPath on pipeline input.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -LoadOptions
Limits, and the encoding or format of a file, as BrowserBookmarksLoadOptions or a hashtable of its properties.

```yaml
Type: BrowserBookmarksLoadOptions
Parameter Sets: Path, LiteralPath, Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Bookmark file, with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Profile
Profile from Get-OfficeBrowserProfile. The browser may be running. While Firefox runs on Windows, its newest automatic backup is read and a warning gives its date.

```yaml
Type: BrowserProfile
Parameter Sets: Profile
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.BrowserData.BrowserProfile`
- `OfficeIMO.BrowserData.BrowserBackupProfile`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserBookmarks`

## RELATED LINKS

- None
