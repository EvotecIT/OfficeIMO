---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Backup-OfficeBrowserProfile
## SYNOPSIS
Backs up the bookmarks, and on request the history, of browser profiles to one ZIP file.

## SYNTAX
### Bookmarks (Default)
```powershell
Backup-OfficeBrowserProfile [-Path] <string> -Profile <BrowserProfile[]> [-NoOriginalFiles] [-FailOnLoss] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### History
```powershell
Backup-OfficeBrowserProfile [-Path] <string> -Profile <BrowserProfile[]> -IncludeHistory [-RemoveQueryStrings] [-NoOriginalFiles] [-FailOnLoss] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The browsers may be running. The finished file is opened and checked before the command returns. A profile that can't be read
is left out and named in a warning. The backup isn't encrypted and shows which sites its owner uses, so keep it where only they can
read it. It never holds passwords, cookies, form data, payment cards, sessions, keys, settings or extensions.

Read the backup with Get-OfficeBrowserProfile -Path, and put its bookmarks into a browser with Restore-OfficeBrowserBookmark.
History can be read and exported from a backup, but not put back.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge, Chrome | Backup-OfficeBrowserProfile -Path ./old-pc.zip
```


### EXAMPLE 2
```powershell
$backup = Get-OfficeBrowserProfile -Browser Edge | Backup-OfficeBrowserProfile -Path ./old-pc.zip -IncludeHistory -RemoveQueryStrings
$backup.Diagnostics
```


## PARAMETERS

### -FailOnLoss
Refuse the backup when a profile can't be read or saved complete.

```yaml
Type: SwitchParameter
Parameter Sets: Bookmarks, History
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeHistory
Also back up visited pages and the download list.

```yaml
Type: SwitchParameter
Parameter Sets: History
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file.

```yaml
Type: SwitchParameter
Parameter Sets: Bookmarks, History
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoOriginalFiles
Leave out the browsers' own bookmark files. The backup then lacks the fields only that browser knows.

```yaml
Type: SwitchParameter
Parameter Sets: Bookmarks, History
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
The ZIP file to write.

```yaml
Type: String
Parameter Sets: Bookmarks, History
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
Profiles from Get-OfficeBrowserProfile. All of them go into the same file.

```yaml
Type: BrowserProfile[]
Parameter Sets: Bookmarks, History
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -RemoveQueryStrings
Remove the query string, the fragment, and a user name and password from every address in the history. Paths and page titles stay, and can still hold search terms and tokens.

```yaml
Type: SwitchParameter
Parameter Sets: History
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.BrowserData.BrowserProfile[]`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserBackup`

## RELATED LINKS

- None
