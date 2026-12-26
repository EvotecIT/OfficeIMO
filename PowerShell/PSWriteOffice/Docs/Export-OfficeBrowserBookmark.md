---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Export-OfficeBrowserBookmark
## SYNOPSIS
Writes bookmarks to an HTML, JSON, Firefox backup, CSV, Markdown or OPML file.

## SYNTAX
### __AllParameterSets
```powershell
Export-OfficeBrowserBookmark [-Path] <string> -Document <BrowserBookmarks> [-Format <BrowserBookmarkFormat>] [-FailOnLoss] [-ReportVariable <string>] [-PassThru] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The file extension picks the format: .html, .json, .jsonlz4, .csv, .md or .opml. Every browser can import the HTML file. What
the format can't hold is named in a warning and in the report of -ReportVariable. To write into a browser's profile, use
Restore-OfficeBrowserBookmark.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeBrowserBookmark -Path ./Bookmarks | Export-OfficeBrowserBookmark -Path ./bookmarks.html
```


### EXAMPLE 2
```powershell
Get-OfficeBrowserBookmark -Path ./bookmarks.html | Export-OfficeBrowserBookmark -Path ./bookmarks.csv -NoClobber -ReportVariable report
            $report.Diagnostics
```


## PARAMETERS

### -Document
Bookmarks from Get-OfficeBrowserBookmark. One file takes one set. Combine several with Merge-OfficeBrowserBookmark.

```yaml
Type: BrowserBookmarks
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -FailOnLoss
Refuse the export when the format can't hold everything, before a file is written.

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

### -Format
The format to write. Needed only to choose between ChromiumJson and FirefoxJson for a .json file. Without it, bookmarks read from a Chromium browser stay in its format.

```yaml
Type: BrowserBookmarkFormat
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: NetscapeHtml, ChromiumJson, FirefoxJson, FirefoxJsonLz4, SafariPropertyList, Csv, Markdown, Opml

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
Parameter Sets: __AllParameterSets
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
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
The file to write.

```yaml
Type: String
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: True
Position: 0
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

- `OfficeIMO.BrowserData.BrowserBookmarks`

## OUTPUTS

- `System.IO.FileInfo`

## RELATED LINKS

- None
