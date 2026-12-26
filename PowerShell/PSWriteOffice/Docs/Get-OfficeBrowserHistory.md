---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeBrowserHistory
## SYNOPSIS
Reads visited pages, downloads, or visits per site or day from a browser profile or a backup.

## SYNTAX
### Profile (Default)
```powershell
Get-OfficeBrowserHistory -Profile <BrowserProfile> [-View <OfficeBrowserHistoryView>] [-Since <DateTimeOffset>] [-Before <DateTimeOffset>] [-HostName <string[]>] [-RemoveQueryStrings] [<CommonParameters>]
```

### BackupProfile
```powershell
Get-OfficeBrowserHistory -BackupProfile <BrowserBackupProfile> [-View <OfficeBrowserHistoryView>] [-Since <DateTimeOffset>] [-Before <DateTimeOffset>] [-HostName <string[]>] [-RemoveQueryStrings] [<CommonParameters>]
```

## DESCRIPTION
History is private. Get the consent of the person it belongs to. Addresses can hold search terms and links that sign their
owner in. -RemoveQueryStrings removes the query string, the fragment, and a user name and password. Paths and page titles stay,
so terms and tokens in them remain. The profile isn't changed and Chromium browsers may keep running. Firefox on
Windows must be closed. The command works on a temporary copy that only you can read, and deletes it. History can't be put back
into a browser.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge | Where-Object IsDefault | Get-OfficeBrowserHistory -View Downloads
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Path ./old-pc.zip |
                Get-OfficeBrowserHistory -View Sites -Since (Get-Date).AddDays(-30) -HostName example.com -RemoveQueryStrings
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

### -Profile
Profile from Get-OfficeBrowserProfile.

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

### -View
Visits (the default), Downloads, Sites or Days. Sites and Days leave out redirects and frames, and Days uses the time zone of this computer.

```yaml
Type: OfficeBrowserHistoryView
Parameter Sets: Profile, BackupProfile
Aliases: None
Possible values: Visits, Downloads, Sites, Days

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

- `OfficeIMO.BrowserData.BrowserVisit`
- `OfficeIMO.BrowserData.BrowserDownload`
- `OfficeIMO.BrowserData.BrowserSiteVisits`
- `OfficeIMO.BrowserData.BrowserDailyVisits`

## RELATED LINKS

- None
