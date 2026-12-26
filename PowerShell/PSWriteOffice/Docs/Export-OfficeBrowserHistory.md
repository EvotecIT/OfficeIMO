---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeBrowserHistory
## SYNOPSIS
Writes the visited pages or the download list of a browser profile or a backup to a CSV, JSON or HTML file.

## SYNTAX
### Profile (Default)
```powershell
Export-OfficeBrowserHistory [-Path] <string> -Profile <BrowserProfile> [-Downloads] [-Since <DateTimeOffset>] [-Before <DateTimeOffset>] [-HostName <string[]>] [-RemoveQueryStrings] [-FailOnLoss] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### BackupProfile
```powershell
Export-OfficeBrowserHistory [-Path] <string> -BackupProfile <BrowserBackupProfile> [-Downloads] [-Since <DateTimeOffset>] [-Before <DateTimeOffset>] [-HostName <string[]>] [-RemoveQueryStrings] [-FailOnLoss] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The file extension picks the format. An HTML file starts with the most visited sites and the visits per day. The file isn't
encrypted and shows what its owner looked at, so get their consent. -RemoveQueryStrings removes the query string,
the fragment, and a user name and password from every address. Paths and page titles stay, and can still hold search terms and
links that sign their owner in.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Export-OfficeBrowserHistory -Path ./history.html -RemoveQueryStrings
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Path ./old-pc.zip | Where-Object Name -eq 'Work' |
                Export-OfficeBrowserHistory -Path ./downloads.csv -Downloads -Since 2026-12-01 -Before 2026-12-08
```


## PARAMETERS

### -BackupProfile
Profile in a backup file that was made with -IncludeHistory.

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

### -Before
Leave out entries at or after this time.

```yaml
Type: DateTimeOffset
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Downloads
Write the download list instead of the visits.

```yaml
Type: SwitchParameter
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FailOnLoss
Refuse the export when an entry can't be written complete, before a file is written.

```yaml
Type: SwitchParameter
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HostName
Keep only these sites. example.com also stands for www.example.com and everything else below it.

```yaml
Type: String[]
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file. Without it the save replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the saved file as a FileInfo. The command writes nothing to the pipeline without this switch.

```yaml
Type: SwitchParameter
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
The file to write: .csv, .json or .html.

```yaml
Type: String
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
Profile from Get-OfficeBrowserProfile. One file takes the history of one profile.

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

### -RemoveQueryStrings
Remove the query string, the fragment, and a user name and password from every address. Paths and page titles stay, and can still hold search terms and tokens.

```yaml
Type: SwitchParameter
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ReportVariable
Name of a variable that receives the save report, without the dollar sign. It is set in the scope that calls the command and
holds the report itself for one document, or an array in pipeline order for several. A save refused because it would lose
content also stores its report, and a save that fails for another reason sets it to $null. Nothing is stored with -WhatIf.

```yaml
Type: String
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Since
Leave out entries before this time.

```yaml
Type: DateTimeOffset
Parameter Sets: Profile, BackupProfile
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

- `OfficeIMO.BrowserData.BrowserProfile`
- `OfficeIMO.BrowserData.BrowserBackupProfile`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
