---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfHeading
## SYNOPSIS
Adds a heading to a PDF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfHeading [-Text] <string> [-Level <int>] [-Alignment <OfficeAlignment>] [-Color <OfficeColor>] [-Bookmark <string>] [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfHeading [-Text] <string> -Document <PdfDocument> [-Level <int>] [-Alignment <OfficeAlignment>] [-Color <OfficeColor>] [-Bookmark <string>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a heading to a PDF document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficePdf -Path .\Examples\Documents\PdfHeadings.pdf {
  Add-OfficePdfHeading -Text 'Service Review' -Level 1 -Color '#1D4ED8'
  Add-OfficePdfHeading -Text 'Open risks' -Level 2
  Add-OfficePdfParagraph -Text 'Heading levels create the report structure.'
}
```

Adds report headings before body content.

### EXAMPLE 2
```powershell
PS> New-OfficePdf -Path .\Runbooks\SQL-Failover.pdf -CreateOutlineFromHeadings {
    PdfHeading 'SQL failover runbook'
    PdfParagraph {
        PdfText 'If the secondary does not come online in 10 minutes, follow '
        PdfText 'Escalation' -LinkBookmark 'escalation'
        PdfText '.'
    }
    PdfHeading 'Preparation' -Level 2
    PdfParagraph 'Confirm the availability group is synchronized.'
    PdfHeading 'Escalation' -Level 2 -Bookmark 'escalation'
    PdfParagraph 'Page the on-call DBA through the incident bridge.'
}
```

Uses heading levels for the outline and a bookmark so text earlier in the document can link to the escalation section.

## PARAMETERS

### -Alignment
Heading alignment.

```yaml
Type: OfficeAlignment
Parameter Sets: Context, Document
Aliases: None
Possible values: Left, Center, Right, Justify, Start, End, Distribute

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bookmark
Bookmark destination attached to the heading.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Color
Optional heading color. Named colors and hexadecimal values are accepted.

```yaml
Type: OfficeColor
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
PDF document to update outside the DSL context.

```yaml
Type: PdfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Level
Heading level, 1 through 3.

```yaml
Type: Int32
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the updated document.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Text
Heading text.

```yaml
Type: String
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfDocument`

## RELATED LINKS

- None
