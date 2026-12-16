---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePdfHtmlOptions
## SYNOPSIS
Creates native semantic or positioned PDF-to-HTML export settings.

## SYNTAX
### Default (Default)
```powershell
New-OfficePdfHtmlOptions [-Profile <PdfHtmlProfile>] [-ImageExportMode <OfficeImageExportMode>] [-MaxEmbeddedImageBytes <Int64>] [-NoMetadata] [-NoPageContainers] [-IncludeLinkAnnotations] [-IncludeFormWidgets] [-Style <OfficeHtmlStyle>] [-Theme <OfficeThemeInput>] [-Shell <OfficeHtmlShell>] [-DefaultStyles <OfficeHtmlStyleDelivery>] [-StylesheetHref <string>] [-Title <string>] [-TitleFallback <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates native semantic or positioned PDF-to-HTML export settings.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficePdfHtmlOptions -Profile PositionedReview
Convert-OfficeDocument -Path ./Review.pdf -To Html -OutputPath ./Review.html -Options $options
```


### EXAMPLE 2
```powershell
$options = New-OfficePdfHtmlOptions -Shell Fragment -NoMetadata -NoPageContainers
Convert-OfficeDocument -Path ./Report.pdf -To Html -AsString -Options $options
```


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

### -ImageExportMode
Embed detected images (Auto, the default, or Embedded), show a Placeholder, or leave them out with None.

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

### -IncludeFormWidgets
Include inert form-widget projections; positioned review enables them by default.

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

### -IncludeLinkAnnotations
Include inert link annotations; positioned review enables them by default.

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

### -MaxEmbeddedImageBytes
Maximum source image bytes embedded in the HTML; zero embeds no nonempty image.

```yaml
Type: Int64
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoMetadata
Exclude source document metadata.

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

### -NoPageContainers
Omit semantic page wrappers and page-number metadata.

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

### -Profile
Semantic content or positioned, inert review HTML; semantic is the default.

```yaml
Type: PdfHtmlProfile
Parameter Sets: Default
Aliases: None
Possible values: Semantic, PositionedReview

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
Layout style of the built-in stylesheet; Report is the default.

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

### -Title
Document title; it replaces the title stored in the PDF.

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

### -TitleFallback
Document title used when the source PDF has no title.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Html.Pdf.PdfHtmlExportOptions`

## RELATED LINKS

- None
