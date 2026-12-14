---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficePowerPointHtmlOptions
## SYNOPSIS
Creates native PowerPoint-to-HTML settings for Convert-OfficeDocument.

## SYNTAX
### Default (Default)
```powershell
New-OfficePowerPointHtmlOptions [-Profile <PowerPointHtmlExportProfile>] [-Theme <OfficeThemeInput>] [-Title <string>] [-IncludeHiddenSlides] [-NoNotes] [-NoTables] [-IncludeHiddenShapes] [-NoExtractionProof] [-NoMasterInventory] [-Heading <OfficeHeadingMode>] [-SlideHeadings <OfficeHeadingMode>] [-NoRenderDiagnostics] [-Style <OfficeVisualThemeKind>] [-Shell <OfficeHtmlShell>] [-DefaultStyles <OfficeHtmlStyleDelivery>] [-StylesheetHref <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates native PowerPoint-to-HTML settings for Convert-OfficeDocument.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficePowerPointHtmlOptions -Theme Modern -NoNotes
Convert-OfficeDocument -Path ./Review.pptx -To Html -OutputPath ./Review.html -Options $options
```


### EXAMPLE 2
```powershell
$options = New-OfficePowerPointHtmlOptions -Profile VisualReview -NoMasterInventory -NoExtractionProof
Convert-OfficeDocument -Path ./Review.pptx -To Html -OutputPath ./Review.visual.html -Options $options
```


## PARAMETERS

### -DefaultStyles
How the built-in styles reach the page: Inline, the default; Link with -StylesheetHref; or None. ExternalFile writes them to a .css file named after the HTML file and needs a save straight to a path, so Convert-OfficeDocument rejects it.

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

### -Heading
Whether the page starts with a visible heading. Include is the default; Omit keeps the HTML title.

```yaml
Type: OfficeHeadingMode
Parameter Sets: Default
Aliases: None
Possible values: Include, Omit

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeHiddenShapes
Include shapes marked hidden.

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

### -IncludeHiddenSlides
Include slides marked hidden.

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

### -NoExtractionProof
Omit slide-aligned extraction proof.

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

### -NoMasterInventory
Omit the master, layout and theme inventory.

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

### -NoNotes
Omit speaker notes.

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

### -NoRenderDiagnostics
Omit visible visual-review render diagnostics.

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

### -NoTables
Omit table content.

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
Semantic slide content or positioned visual review.

```yaml
Type: PowerPointHtmlExportProfile
Parameter Sets: Default
Aliases: None
Possible values: SemanticSlides, VisualReview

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

### -SlideHeadings
Whether each slide starts with a heading such as "Slide 1". Include is the default.

```yaml
Type: OfficeHeadingMode
Parameter Sets: Default
Aliases: None
Possible values: Include, Omit

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Style
Layout style of the built-in stylesheet; WordLike is the default.

```yaml
Type: OfficeVisualThemeKind
Parameter Sets: Default
Aliases: None
Possible values: Plain, WordLike, TechnicalDocument, GitHubLike, Compact, Report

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
Optional theme whose colors and fonts the built-in styles use.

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
Optional HTML document title.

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

- `OfficeIMO.PowerPoint.Html.PowerPointHtmlExportOptions`

## RELATED LINKS

- None
