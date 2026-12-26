---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeBrowserExtension
## SYNOPSIS
Lists the extensions and themes of a browser profile.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeBrowserExtension -Profile <BrowserProfile> [<CommonParameters>]
```

## DESCRIPTION
Every item has its name, version, source, state, permissions and the sites it may read and change. The browser's own parts
are in the list too, with the source BuiltIn. Only the browser's list and the extensions' manifests and translations are read,
never what an extension stored. The browser may keep running. Safari's extensions can't be listed.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserProfile -Browser Edge | Get-OfficeBrowserExtension | Where-Object Source -ne BuiltIn
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserProfile -Path 'E:\Users\*\AppData\Local\Google\Chrome\User Data' | Get-OfficeBrowserExtension |
                Where-Object { $_.IsEnabled -and $_.CanAccessAllSites -and $_.Source -notin 'BuiltIn', 'Store', 'Policy' }
```


### EXAMPLE 3
```powershell
Get-OfficeBrowserProfile -Browser Chrome | Get-OfficeBrowserExtension | Where-Object StoreUrl |
                Select-Object ProfileName, Name, StoreUrl | Export-Csv ./extensions.csv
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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.BrowserData.BrowserProfile`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserExtensionInfo`

## RELATED LINKS

- None
