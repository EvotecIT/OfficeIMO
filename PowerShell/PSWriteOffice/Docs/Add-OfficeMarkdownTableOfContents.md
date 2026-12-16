---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeMarkdownTableOfContents
## SYNOPSIS
Adds a Markdown table of contents placeholder.

## SYNTAX
### Placement (Default)
```powershell
Add-OfficeMarkdownTableOfContents [-Title <string>] [-MinLevel <int>] [-MaxLevel <int>] [-Numbered] [-TitleLevel <int>] [-Placement <MarkdownTocPlacement>] [-PassThru] [<CommonParameters>]
```

### DocumentPlacement
```powershell
Add-OfficeMarkdownTableOfContents -Document <MarkdownDocument> [-Title <string>] [-MinLevel <int>] [-MaxLevel <int>] [-Numbered] [-TitleLevel <int>] [-Placement <MarkdownTocPlacement>] [-PassThru] [<CommonParameters>]
```

### DocumentSection
```powershell
Add-OfficeMarkdownTableOfContents -Document <MarkdownDocument> -Section <string> [-Title <string>] [-MinLevel <int>] [-MaxLevel <int>] [-Numbered] [-TitleLevel <int>] [-PassThru] [<CommonParameters>]
```

### Section
```powershell
Add-OfficeMarkdownTableOfContents -Section <string> [-Title <string>] [-MinLevel <int>] [-MaxLevel <int>] [-Numbered] [-TitleLevel <int>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a Markdown table of contents placeholder.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeMarkdown -Path .\Report.md {
    Add-OfficeMarkdownHeading -Level 1 -Text 'Release Report'
    Add-OfficeMarkdownHeading -Level 2 -Text 'Summary'
    Add-OfficeMarkdownParagraph -Text 'Current state and risks.'
    Add-OfficeMarkdownHeading -Level 2 -Text 'Appendix'
    Add-OfficeMarkdownParagraph -Text 'Supporting evidence.'
    Add-OfficeMarkdownTableOfContents -Title 'Contents' -MinLevel 2 -MaxLevel 3 -Placement Top
}
```

Inserts a generated table of contents for headings in the document.

### EXAMPLE 2
```powershell
PS> New-OfficeMarkdown -Path .\Docs\Runbook.md {
    MarkdownHeading 'Payroll service runbook'
    MarkdownTableOfContents -Title 'Contents' -MinLevel 2 -MaxLevel 3 -Numbered -Placement Top
    MarkdownHeading 'Start and stop' -Level 2
    MarkdownHeading 'Health checks' -Level 2
    MarkdownHeading 'Database' -Level 3
    MarkdownHeading 'Queues' -Level 3
    MarkdownHeading 'Escalation' -Level 2
}
```

Adds a titled, numbered table of contents covering levels 2 and 3.

## PARAMETERS

### -Document
Markdown document to update outside the DSL context.

```yaml
Type: MarkdownDocument
Parameter Sets: DocumentPlacement, DocumentSection
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -MaxLevel
Maximum heading depth included in the table of contents.

```yaml
Type: Int32
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MinLevel
Minimum heading depth included in the table of contents.

```yaml
Type: Int32
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Numbered
Generate an ordered table of contents list.

```yaml
Type: SwitchParameter
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the block this command added.

```yaml
Type: SwitchParameter
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Placement
Where to place the TOC.

```yaml
Type: MarkdownTocPlacement
Parameter Sets: Placement, DocumentPlacement
Aliases: None
Possible values: Current, Top, PreviousHeading

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Section
Scope the TOC to the named section heading.

```yaml
Type: String
Parameter Sets: DocumentSection, Section
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Title
Heading text displayed above the generated table of contents.

```yaml
Type: String
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -TitleLevel
Heading level used for the TOC title.

```yaml
Type: Int32
Parameter Sets: Placement, DocumentPlacement, DocumentSection, Section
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

- `OfficeIMO.Markdown.MarkdownDocument`

## OUTPUTS

- `OfficeIMO.Markdown.IMarkdownBlock`

## RELATED LINKS

- None
