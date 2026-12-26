---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeBrowserProfile
## SYNOPSIS
Lists the browser profiles in a folder you name, or in a backup file.

## SYNTAX
### Path (Default)
```powershell
Get-OfficeBrowserProfile [-Path] <string[]> [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeBrowserProfile -LiteralPath <string[]> [<CommonParameters>]
```

### Browser
```powershell
Get-OfficeBrowserProfile -Browser <BrowserKind[]> [<CommonParameters>]
```

## DESCRIPTION
Name the browser's data folder, one profile folder, or a ZIP file from Backup-OfficeBrowserProfile. With -Browser the
command looks in the folder that browser documents for the current user. Nothing else is searched. This command
reads only profile names and browser versions; the other browser commands read what they are named after. Account names and email
addresses are left out, and passwords, cookies, form data, payment cards, sessions and keys are never opened.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data'
```


### EXAMPLE 3
```powershell
Get-OfficeBrowserProfile -Path ./old-pc.zip | Select-Object Browser, Name, BookmarkCount, HasHistory
```


## PARAMETERS

### -Browser
Browsers whose documented folder of the current user is listed. Safari has one only on macOS.

```yaml
Type: BrowserKind[]
Parameter Sets: Browser
Aliases: None
Possible values: Chromium, Chrome, Edge, Brave, Firefox, Safari, Opera, Vivaldi

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal path of a browser data folder, profile folder or backup file. Binds from FullName and PSPath on pipeline input.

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

### -Path
Browser data folder, profile folder or backup file, with FileSystem wildcard expansion.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserProfile`
- `OfficeIMO.BrowserData.BrowserBackupProfile`

## RELATED LINKS

- None
