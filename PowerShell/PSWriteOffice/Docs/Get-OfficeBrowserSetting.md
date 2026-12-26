---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeBrowserSetting
## SYNOPSIS
Reads a short, fixed list of settings of a browser profile.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeBrowserSetting -Profile <BrowserProfile> [-RemoveQueryStrings] [<CommonParameters>]
```

## DESCRIPTION
The list has the home page, what opens at the start, the search engine, the download folder, the languages, and whether
saving passwords and forms, sync and Safe Browsing are on. An empty value means that the setting isn't stored or isn't clear,
usually because it is at its default. What a company policy or an extension forces isn't in the profile, so the browser may behave
differently. Accounts, saved passwords and everything else are never read. The browser may keep running. Safari's settings can't be read.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge | Get-OfficeBrowserSetting -RemoveQueryStrings
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data' | Get-OfficeBrowserSetting |
                Where-Object IsSafeBrowsingOn -eq $false
```


## PARAMETERS

### -Profile
Profile from Get-OfficeBrowserProfile.

```yaml
Type: BrowserProfile
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -RemoveQueryStrings
Remove the query string and the fragment from the home and startup pages. A user name and password in front of the host are always removed. Paths stay, and can still hold passwords and tokens.

```yaml
Type: SwitchParameter
Parameter Sets: __AllParameterSets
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

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserSettingsInfo`

## RELATED LINKS

- None
