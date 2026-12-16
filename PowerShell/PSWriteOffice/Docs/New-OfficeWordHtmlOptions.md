---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeWordHtmlOptions
## SYNOPSIS
Creates native Word-to-HTML options for Convert-OfficeDocument.

## SYNTAX
### Default (Default)
```powershell
New-OfficeWordHtmlOptions [-Font <string>] [-NoFontStyles] [-NoListStyles] [-IncludeParagraphClasses] [-IncludeRunClasses] [-Style <OfficeHtmlStyle>] [-Theme <OfficeThemeInput>] [-Shell <OfficeHtmlShell>] [-DefaultStyles <OfficeHtmlStyleDelivery>] [-StylesheetHref <string>] [-ImageExportMode <OfficeImageExportMode>] [-ImageDirectory <string>] [-ExcludeFootnotes] [<CommonParameters>]
```

## DESCRIPTION
Creates native Word-to-HTML options for Convert-OfficeDocument.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeWordHtmlOptions -IncludeParagraphClasses -IncludeRunClasses
Convert-OfficeDocument -Path ./Guide.docx -To Html -OutputPath ./Guide.html -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeWordHtmlOptions -IncludeParagraphClasses -IncludeRunClasses -ImageExportMode Files
Get-ChildItem -Path .\Guides -Filter *.docx |
    Convert-OfficeDocument -To Html -OutputDirectory .\Site\Guides -Options $options
```

Converts each guide to HTML with style classes for the site stylesheet and image files instead of embedded data.

## PARAMETERS

### -DefaultStyles
How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; ExternalFile, a .css file written next to the HTML file; or None.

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

### -ExcludeFootnotes
Omit footnotes from the exported HTML.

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

### -ImageDirectory
Filesystem folder for images written as files; the default is a folder beside the saved HTML file.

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

### -Shell
A complete HTML document, the default, or a fragment to place in another page.

```yaml
Type: OfficeHtmlShell
Parameter Sets: Default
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
Parameter Sets: Default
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
Parameter Sets: Default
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
