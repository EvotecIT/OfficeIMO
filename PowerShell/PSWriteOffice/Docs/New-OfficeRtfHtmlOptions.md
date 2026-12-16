---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeRtfHtmlOptions
## SYNOPSIS
Creates RTF-to-HTML options for Convert-OfficeDocument.

## SYNTAX
### __AllParameterSets
```powershell
New-OfficeRtfHtmlOptions [-Style <OfficeHtmlStyle>] [-Theme <OfficeThemeInput>] [-Shell <OfficeHtmlShell>] [-DefaultStyles <OfficeHtmlStyleDelivery>] [-StylesheetHref <string>] [-Title <string>] [-NoMetadata] [-NoEncapsulatedHtml] [-ImageExportMode <OfficeImageExportMode>] [-MaxEmbeddedImageBytes <long>] [<CommonParameters>]
```

## DESCRIPTION
Creates native WordHtmlExportOptions settings for document operations.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeRtfHtmlOptions -DefaultStyles ExternalFile
Convert-OfficeDocument -Path ./Letter.rtf -To Html -OutputPath ./Letter.html -Options $options
```


### EXAMPLE 2
```powershell
$options = New-OfficeRtfHtmlOptions -ImageExportMode Embedded -NoEncapsulatedHtml
Convert-OfficeDocument -Path ./Message.rtf -To Html -OutputPath ./Message.html -Options $options
```


## PARAMETERS

### -DefaultStyles
How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; ExternalFile, a .css file written next to the HTML file; or None.

```yaml
Type: OfficeHtmlStyleDelivery
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Inline, None, Link, ExternalFile

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageExportMode
How images are written: None, the default, leaves them out and reports each one; Embedded or Auto writes them into the page as data URIs.

```yaml
Type: OfficeImageExportMode
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Auto, Embedded, Files, Placeholder, None

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxEmbeddedImageBytes
Largest image in bytes that is embedded. Larger images are left out and reported. Defaults to 1,000,000.

```yaml
Type: Int64
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoEncapsulatedHtml
Convert the RTF body even when the file carries the original Outlook HTML. By default that HTML is used.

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

### -NoMetadata
Leave the RTF document properties, such as its title and author, out of the HTML head. A -Title is still written.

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

### -Shell
A complete HTML document, the default, or a fragment to place in another page.

```yaml
Type: OfficeHtmlShell
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Document, Fragment

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Style
Layout style of the built-in stylesheet; WordLike is the default.

```yaml
Type: OfficeHtmlStyle
Parameter Sets: __AllParameterSets
Aliases: None
Possible values: Plain, WordLike, TechnicalDocument, GitHubLike, Compact, Report, Clean, GitHubLight, GitHubDark, ChatLight, ChatDark, ChatAuto

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StylesheetHref
Address of your own stylesheet, used with -DefaultStyles Link.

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

### -Theme
Colors and fonts that replace those of -Style: a built-in theme name, an OfficeTheme, or a Word, Excel or PowerPoint document or template to take them from.

```yaml
Type: OfficeThemeInput
Parameter Sets: __AllParameterSets
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Page title. Without it the RTF title is used.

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

- `None`

## OUTPUTS

- `OfficeIMO.Html.RtfHtmlExportOptions`

## RELATED LINKS

- None
