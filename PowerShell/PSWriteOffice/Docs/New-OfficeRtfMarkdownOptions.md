---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeRtfMarkdownOptions
## SYNOPSIS
Creates native RtfMarkdownExportOptions settings for document operations.

## SYNTAX
### Default (Default)
```powershell
New-OfficeRtfMarkdownOptions [-IncludeHiddenText] [-NoUnsupportedHtmlComments] [<CommonParameters>]
```

## DESCRIPTION
Creates native RtfMarkdownExportOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeRtfMarkdownOptions
```


### EXAMPLE 2
```powershell
PS> $markdown = New-OfficeRtfMarkdownOptions -NoUnsupportedHtmlComments
Get-ChildItem -Path .\Procedures -Filter *.rtf | Convert-OfficeDocument -To Markdown -OutputDirectory .\Wiki\Procedures -Options $markdown
```

Converts each procedure without HTML comments for content Markdown cannot express.

## PARAMETERS

### -IncludeHiddenText
IncludeHiddenText override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoUnsupportedHtmlComments
NoUnsupportedHtmlComments override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default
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

- `None`

## OUTPUTS

- `OfficeIMO.Rtf.Markdown.RtfMarkdownExportOptions`

## RELATED LINKS

- None
