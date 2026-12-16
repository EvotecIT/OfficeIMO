---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeMarkdownWordOptions
## SYNOPSIS
Creates native Markdown-to-Word settings, including an engine-owned template path.

## SYNTAX
### Default (Default)
```powershell
New-OfficeMarkdownWordOptions [-Template <string>] [-BookmarkName <string>] [-ContentControlTag <string>] [-ContentControlAlias <string>] [-KeepPlaceholder] [-NoFrontMatter] [-Font <string>] [-BaseUri <string>] [-AllowLocalImages] [-AllowedImageDirectory <string[]>] [-Theme <OfficeThemeInput>] [-AllowRemoteImages] [-LoadOptions <MarkdownLoadOptions>] [-NormalizeInput <MarkdownInputNormalizationPreset>] [-NoDataUriImages] [-MaxDataUriImageBytes <Int64>] [-PreferNarrativeSingleLineDefinitions] [-ImageFit <WordMarkdownImageFitMode>] [-MaxImageWidth <OfficeLength>] [-MaxImageHeight <OfficeLength>] [-MaxImageWidthPercentOfContent <Double>] [-DefaultParagraphStyle <string>] [-PreferDocumentStyles] [<CommonParameters>]
```

### Profile
```powershell
New-OfficeMarkdownWordOptions [-Template <string>] [-BookmarkName <string>] [-ContentControlTag <string>] [-ContentControlAlias <string>] [-KeepPlaceholder] [-NoFrontMatter] [-Font <string>] [-BaseUri <string>] [-AllowLocalImages] [-AllowedImageDirectory <string[]>] [-Theme <OfficeThemeInput>] [-AllowRemoteImages] [-LoadOptions <MarkdownLoadOptions>] [-Profile <MarkdownDialectProfile>] [-NormalizeInput <MarkdownInputNormalizationPreset>] [-NoDataUriImages] [-MaxDataUriImageBytes <Int64>] [-PreferNarrativeSingleLineDefinitions] [-ImageFit <WordMarkdownImageFitMode>] [-MaxImageWidth <OfficeLength>] [-MaxImageHeight <OfficeLength>] [-MaxImageWidthPercentOfContent <Double>] [-DefaultParagraphStyle <string>] [-PreferDocumentStyles] [<CommonParameters>]
```

## DESCRIPTION
Creates native Markdown-to-Word settings, including an engine-owned template path.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeMarkdownWordOptions -Template .\Templates\Runbook.dotx -BookmarkName Body
Convert-OfficeDocument -Path .\Runbook.md -To Word -OutputPath .\Runbook.docx -Options $options
```


### EXAMPLE 2
```powershell
PS> $options = New-OfficeMarkdownWordOptions -Template .\Templates\Runbook.dotx -BookmarkName Body -AllowLocalImages -AllowedImageDirectory .\docs\images -ImageFit PageContentWidth
Convert-OfficeDocument -Path .\docs\sql-failover.md -To Word -OutputPath .\Runbooks\SQL-Failover.docx -Options $options
```

Places the converted runbook at the Body bookmark of the company template and only reads images from the docs folder.

## PARAMETERS

### -AllowedImageDirectory
AllowedImageDirectory override; omission preserves the native default.

```yaml
Type: String[]
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowLocalImages
AllowLocalImages override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowRemoteImages
Allow the native bounded HTTP image loader. Omission keeps remote images disabled.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BaseUri
BaseUri override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BookmarkName
BookmarkName override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ContentControlAlias
ContentControlAlias override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ContentControlTag
ContentControlTag override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -DefaultParagraphStyle
Paragraph style, by identifier or name, for Markdown paragraphs outside lists. The template must define it unless it is a built-in style. With -PreferDocumentStyles, quoted paragraphs take the template's quote style instead when it has one.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Font
Font override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ImageFit
Width images are fitted to: the text width less list and quote indents (the default), the page text width, or None.

```yaml
Type: WordMarkdownImageFitMode
Parameter Sets: Default, Profile
Aliases: None
Possible values: None, PageContentWidth, ContextContentWidth

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -KeepPlaceholder
KeepPlaceholder override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LoadOptions
LoadOptions override; omission preserves the native default.

```yaml
Type: MarkdownLoadOptions
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxDataUriImageBytes
MaxDataUriImageBytes override; omission preserves the native default.

```yaml
Type: Int64
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxImageHeight
MaxImageHeight override; omission preserves the native default.

```yaml
Type: OfficeLength
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxImageWidth
MaxImageWidth override; omission preserves the native default.

```yaml
Type: OfficeLength
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxImageWidthPercentOfContent
MaxImageWidthPercentOfContent override; omission preserves the native default.

```yaml
Type: Double
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoDataUriImages
NoDataUriImages override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoFrontMatter
NoFrontMatter override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NormalizeInput
NormalizeInput override; omission preserves the native default.

```yaml
Type: MarkdownInputNormalizationPreset
Parameter Sets: Default, Profile
Aliases: None
Possible values: None, IntelligenceXTranscript, IntelligenceXTranscriptStrict, DocsLoose

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreferDocumentStyles
Format block quotes with the template's quote style instead of a direct indent; nested levels add an indent to the style's own. Without a quote style in the template, block quotes keep the direct indent.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PreferNarrativeSingleLineDefinitions
PreferNarrativeSingleLineDefinitions override; omission preserves the native default.

```yaml
Type: SwitchParameter
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
Profile override; omission preserves the native default.

```yaml
Type: MarkdownDialectProfile
Parameter Sets: Profile
Aliases: None
Possible values: OfficeIMO, CommonMark, GitHubFlavoredMarkdown, Portable

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Template
Template override; omission preserves the native default.

```yaml
Type: String
Parameter Sets: Default, Profile
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Theme
Built-in theme, shared theme object or theme template.

```yaml
Type: OfficeThemeInput
Parameter Sets: Default, Profile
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

- `OfficeIMO.Word.Markdown.MarkdownWordExportOptions`

## RELATED LINKS

- None
