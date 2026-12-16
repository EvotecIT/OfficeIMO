---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# New-OfficeMarkdownPowerPointOptions
## SYNOPSIS
Creates native Markdown slide boundaries, speaker-note, front-matter and image policies.

## SYNTAX
### Default (Default)
```powershell
New-OfficeMarkdownPowerPointOptions [-SlideBreak <MarkdownSlideBreak>] [-TitleHeadingLevel <Int32>] [-NoBlockquoteNotes] [-NoFrontMatter] [-SlideSize <PowerPointSlideSizePreset>] [-BaseDirectory <string>] [-AllowLocalImages] [-AllowedImageDirectory <string[]>] [-AllowRemoteImages] [-NoDataUriImages] [-MaxDataUriImageBytes <Int64>] [-Profile <MarkdownDialectProfile>] [<CommonParameters>]
```

### LoadOptions
```powershell
New-OfficeMarkdownPowerPointOptions -LoadOptions <MarkdownLoadOptions> [-SlideBreak <MarkdownSlideBreak>] [-TitleHeadingLevel <Int32>] [-NoBlockquoteNotes] [-NoFrontMatter] [-SlideSize <PowerPointSlideSizePreset>] [-BaseDirectory <string>] [-AllowLocalImages] [-AllowedImageDirectory <string[]>] [-AllowRemoteImages] [-NoDataUriImages] [-MaxDataUriImageBytes <Int64>] [<CommonParameters>]
```

## DESCRIPTION
Creates native Markdown slide boundaries, speaker-note, front-matter and image policies.

## EXAMPLES

### EXAMPLE 1
```powershell
$options = New-OfficeMarkdownPowerPointOptions -SlideBreak Heading -TitleHeadingLevel 2
Convert-OfficeDocument -Path ./Kickoff.md -To PowerPoint -OutputPath ./Kickoff.pptx -Options $options
```


### EXAMPLE 2
```powershell
PS> $deck = New-OfficeMarkdownPowerPointOptions -SlideBreak Heading -TitleHeadingLevel 2 -AllowLocalImages -AllowedImageDirectory .\docs\images
Get-ChildItem -Path .\docs -Filter *.md |
    Convert-OfficeDocument -To PowerPoint -OutputDirectory .\Decks -Theme Boardroom -Options $deck
```

Each level-2 heading becomes a slide title, local images are read from one folder and every deck uses the Boardroom theme from Convert-OfficeDocument -Theme.

## PARAMETERS

### -AllowedImageDirectory
Allowed local image directories.

```yaml
Type: String[]
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowLocalImages
Allow native local image loading within the configured roots.

```yaml
Type: SwitchParameter
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -AllowRemoteImages
Allow the native bounded HTTP image loader.

```yaml
Type: SwitchParameter
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BaseDirectory
Base directory for relative images.

```yaml
Type: String
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LoadOptions
Native parser, normalization and input-limit policy, captured independently.

```yaml
Type: MarkdownLoadOptions
Parameter Sets: LoadOptions
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MaxDataUriImageBytes
Maximum decoded data URI image bytes.

```yaml
Type: Int64
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoBlockquoteNotes
Keep blockquotes visible instead of placing them in speaker notes.

```yaml
Type: SwitchParameter
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoDataUriImages
Disable data URI images.

```yaml
Type: SwitchParameter
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoFrontMatter
Ignore title, subtitle and author front matter.

```yaml
Type: SwitchParameter
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Profile
Native Markdown dialect profile; mutually exclusive with LoadOptions.

```yaml
Type: MarkdownDialectProfile
Parameter Sets: Default
Aliases: None
Possible values: OfficeIMO, CommonMark, GitHubFlavoredMarkdown, Portable

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SlideBreak
Native boundaries that begin a slide.

```yaml
Type: MarkdownSlideBreak
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values: ThematicBreakOrHeading, ThematicBreak, Heading

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SlideSize
Native presentation canvas preset.

```yaml
Type: PowerPointSlideSizePreset
Parameter Sets: Default, LoadOptions
Aliases: None
Possible values: Screen4x3, Screen16x9, Screen16x10

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TitleHeadingLevel
Heading level used for slide titles.

```yaml
Type: Int32
Parameter Sets: Default, LoadOptions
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

- `OfficeIMO.Workflows.MarkdownPowerPointExportOptions`

## RELATED LINKS

- None
