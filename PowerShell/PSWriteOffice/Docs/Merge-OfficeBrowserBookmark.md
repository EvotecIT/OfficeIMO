---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Merge-OfficeBrowserBookmark
## SYNOPSIS
Merges several sets of bookmarks into the first one.

## SYNTAX
### __AllParameterSets
```powershell
Merge-OfficeBrowserBookmark [-Document] <BrowserBookmarks[]> [<CommonParameters>]
```

## DESCRIPTION
The first set gets what it doesn't have yet from each of the others, and is returned. Folders match by name and place. A
bookmark whose address is already anywhere in the first set is left out. Nothing is written to a file or a browser. Use -Verbose
to see how many bookmarks each set added.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserBookmark -Path ./edge.html, ./chrome.html | Merge-OfficeBrowserBookmark | Export-OfficeBrowserBookmark -Path ./all.html
```


### EXAMPLE 2
```powershell
$all = Get-OfficeBrowserProfile -Path ./old-pc.zip | Get-OfficeBrowserBookmark | Merge-OfficeBrowserBookmark
$all.GetBookmarks() | Sort-Object Title | Select-Object Title, Url
```


## PARAMETERS

### -Document
Bookmarks from Get-OfficeBrowserBookmark. The first set is changed and returned, the others stay as they are.

```yaml
Type: BrowserBookmarks[]
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.BrowserData.BrowserBookmarks[]`

## OUTPUTS

- `OfficeIMO.BrowserData.BrowserBookmarks`

## RELATED LINKS

- None
