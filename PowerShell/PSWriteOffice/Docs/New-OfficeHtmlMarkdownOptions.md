---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeHtmlMarkdownOptions
## SYNOPSIS
Creates native HTML-to-Markdown import and writer settings without converting or writing files.

## SYNTAX
### Default (Default)
```powershell
New-OfficeHtmlMarkdownOptions [-BaseOptions <HtmlMarkdownExportOptions>] [-Portable] [-BaseUri <string>] [-IncludeDocumentChrome] [-PreserveScriptsAndStyles] [-UnknownBlockHandling <MarkdownHtmlUnknownTagHandling>] [-UnknownInlineHandling <MarkdownHtmlUnknownTagHandling>] [-MaxInputCharacters <Int32>] [-ImageExportMode <OfficeImageExportMode>] [-ImageDirectory <string>] [-ListingCardMetadataMode <MarkdownHtmlListingCardMetadataMode>] [-MaxTableExpandedColumns <Int32>] [-SaveOptions <MarkdownSaveOptions>] [-WriteProfile <MarkdownOutputProfile>] [-ImageRenderingMode <MarkdownImageRenderingMode>] [-LineEnding <OfficeLineEnding>] [-UnorderedListMarker <string>] [<CommonParameters>]
```

## DESCRIPTION
Creates native HTML-to-Markdown import and writer settings without converting or writing files.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeHtmlMarkdownOptions -Portable -LineEnding LF
Convert-OfficeDocument -Path ./Report.html -To Markdown -OutputPath ./Report.md -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeHtmlMarkdownOptions -BaseUri 'https://wiki.example.com/' -ImageExportMode Files -ImageDirectory .\Wiki\images -UnknownInlineHandling Bypass
Get-ChildItem .\Export -Filter *.html | Convert-OfficeDocument -To Markdown -OutputDirectory .\Wiki -Options $options
```

Resolves relative links against the old wiki address, saves embedded images as files and drops inline HTML that Markdown cannot express.

## PARAMETERS

### -BaseOptions
Native settings to copy before applying explicit changes.

```yaml
Type: HtmlMarkdownExportOptions
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -BaseUri
Absolute base URI for relative links and images.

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
Literal directory for image files; creating options does not create it.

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
What to do with data URI images: keep them Embedded, the default, write Files to -ImageDirectory, or None to drop them.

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

### -ImageRenderingMode
How the Markdown writer serializes images.

```yaml
Type: MarkdownImageRenderingMode
Parameter Sets: Default
Aliases: None
Possible values: RichMarkdown, PortableMarkdown, Html, HtmlWhenSized

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -IncludeDocumentChrome
Include the complete HTML document instead of only its body.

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

### -LineEnding
Output line endings.

```yaml
Type: OfficeLineEnding
Parameter Sets: Default
Aliases: None
Possible values: LF, CRLF, CR

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ListingCardMetadataMode
Preserve or suppress repeated listing-card metadata.

```yaml
Type: MarkdownHtmlListingCardMetadataMode
Parameter Sets: Default
Aliases: None
Possible values: Preserve, SuppressInRepeatedCards

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxInputCharacters
Maximum accepted HTML input characters; null removes a copied limit.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxTableExpandedColumns
Maximum columns after expanding HTML table spans.

```yaml
Type: Int32
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Portable
Start with the native portable profile instead of the OfficeIMO profile.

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

### -PreserveScriptsAndStyles
Retain script and style elements in the generated Markdown.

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

### -SaveOptions
Native Markdown writer settings to copy.

```yaml
Type: MarkdownSaveOptions
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -UnknownBlockHandling
Block elements without a Markdown form: Preserve their HTML, the default, Drop them, Bypass to keep only their content, or Raise an error.

```yaml
Type: MarkdownHtmlUnknownTagHandling
Parameter Sets: Default
Aliases: None
Possible values: Preserve, Drop, Bypass, Raise

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -UnknownInlineHandling
Inline elements without a Markdown form: Preserve their HTML, the default, Drop them, Bypass to keep only their content, or Raise an error.

```yaml
Type: MarkdownHtmlUnknownTagHandling
Parameter Sets: Default
Aliases: None
Possible values: Preserve, Drop, Bypass, Raise

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -UnorderedListMarker
Unordered list marker.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values: -, *, +

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -WriteProfile
Start with a named Markdown writer profile.

```yaml
Type: MarkdownOutputProfile
Parameter Sets: Default
Aliases: None
Possible values: OfficeIMO, CommonMark, GitHubFlavoredMarkdown, Portable

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions`

## OUTPUTS

- `OfficeIMO.Markdown.Html.HtmlMarkdownExportOptions`

## RELATED LINKS

- None
