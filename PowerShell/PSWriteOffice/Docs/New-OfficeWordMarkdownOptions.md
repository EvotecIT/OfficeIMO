---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeWordMarkdownOptions
## SYNOPSIS
Creates native Word-to-Markdown options for Convert-OfficeDocument.

## SYNTAX
### Default (Default)
```powershell
New-OfficeWordMarkdownOptions [-Font <string>] [-IncludeUnderline] [-IncludeHighlight] [-ImageExportMode <OfficeImageExportMode>] [-ImageDirectory <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates native Word-to-Markdown options for Convert-OfficeDocument.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeWordMarkdownOptions -IncludeUnderline -IncludeHighlight
Convert-OfficeDocument -Path ./Runbook.docx -To Markdown -OutputPath ./Runbook.md -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeWordMarkdownOptions -ImageExportMode Files -ImageDirectory .\docs\images
Get-ChildItem -Path .\Runbooks -Filter *.docx |
    Convert-OfficeDocument -To Markdown -OutputDirectory .\docs -Options $options
```

Converts each runbook to Markdown and writes its images as files next to the pages.

## PARAMETERS

### -Font
Font family whose runs become inline code; omission uses the native monospace resolver.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageDirectory
Filesystem folder for images written as files; this command does not create it.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageExportMode
How images are written: Embedded data URIs, Files that the Markdown links, or Auto, the default, which writes files beside a saved Markdown file.

```yaml
Type: OfficeImageExportMode
Parameter Sets: Default
Aliases: None
Possible values: Auto, Embedded, Files, Placeholder, None

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeHighlight
Wrap highlighted text in double equals signs.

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

### -IncludeUnderline
Wrap underlined text in HTML underline tags.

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

- `OfficeIMO.Word.Markdown.WordMarkdownExportOptions`

## RELATED LINKS

- None
