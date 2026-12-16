---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfHorizontalRule
## SYNOPSIS
Adds a horizontal rule divider to a generated PDF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfHorizontalRule [-StrokeWidth <OfficeLength>] [-StrokeColor <OfficeColor>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfHorizontalRule -Document <PdfDocument> [-StrokeWidth <OfficeLength>] [-StrokeColor <OfficeColor>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a horizontal rule divider to a generated PDF document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficePdf -Path .\Examples\Documents\PdfDivider.pdf {
  Add-OfficePdfHeading -Text 'Executive summary'
  Add-OfficePdfParagraph -Text 'The service is healthy.'
  Add-OfficePdfHorizontalRule -StrokeColor '#CBD5E1' -StrokeWidth 0.75 -SpacingBefore 10 -SpacingAfter 10
  Add-OfficePdfHeading -Text 'Signals' -Level 2
}
```

Adds a visual divider between generated PDF sections.

### EXAMPLE 2
```powershell
PS> New-OfficePdf -Path .\Reports\Change-Approval.pdf {
    PdfHeading 'Change approval'
    PdfParagraph 'The change board approved CHG0042 for the 8 November window.'
    PdfHorizontalRule -StrokeWidth 1.5pt -StrokeColor Accent1 -SpacingBefore 24pt -SpacingAfter 6pt
    PdfParagraph 'Approved by: Change advisory board'
}
```

Adds a thicker rule with extra space above it to set off the approval area at the end of a report.

## PARAMETERS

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

### -SpacingAfter
Spacing after the rule in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SpacingBefore
Spacing before the rule in PDF points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -StrokeColor
Rule line color. Named colors and hexadecimal values are accepted.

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

### -StrokeWidth
Rule line width; a number means points.

```yaml
Type: OfficeLength
Parameter Sets: Context, Document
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

- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfDocument`

## RELATED LINKS

- None
