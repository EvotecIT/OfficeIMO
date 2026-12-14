---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeRtfHtmlOptions
## SYNOPSIS
Creates settings for converting RTF to HTML through the Word document model.

## SYNTAX
### Default (Default)
```powershell
New-OfficeRtfHtmlOptions [-Font <string>] [-NoFontStyles] [-NoListStyles] [-IncludeParagraphClasses] [-IncludeRunClasses] [-DefaultStyles <OfficeHtmlStyleDelivery>] [-ImageExportMode <OfficeImageExportMode>] [<CommonParameters>]
```

## DESCRIPTION
Creates native WordHtmlExportOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeRtfHtmlOptions -IncludeParagraphClasses -DefaultStyles None
Convert-OfficeDocument -Path ./Letter.rtf -To Html -OutputPath ./Letter.html -Options $options
```


## PARAMETERS

### -DefaultStyles
How the built-in styles reach the page: Inline, the default, or None. ExternalFile writes them to a .css file named after the HTML file and needs a save straight to a path, so Convert-OfficeDocument rejects it.

```yaml
Type: OfficeHtmlStyleDelivery
Parameter Sets: Default
Aliases: None
Possible values: Inline, None, Link, ExternalFile

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Font
Font family applied to exported text.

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
How images are written: Embedded data URIs, Files that the page links, or Auto, the default, which embeds them.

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

### -IncludeParagraphClasses
Write paragraph styles as CSS classes.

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

### -IncludeRunClasses
Write character styles as CSS classes.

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

### -NoFontStyles
Leave out run font information.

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

### -NoListStyles
Leave out list style information.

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

- `OfficeIMO.Word.Html.WordHtmlExportOptions`

## RELATED LINKS

- None
