---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfRow
## SYNOPSIS
Adds a row of side-by-side PdfColumn blocks.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfRow [-Content] <scriptblock> [-Gap <OfficeLength>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [-KeepTogether] [-KeepWithNext] [-ColumnSeparatorColor <OfficeColor>] [-ColumnSeparatorWidth <OfficeLength>] [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfRow [-Content] <scriptblock> -Document <PdfDocument> [-Gap <OfficeLength>] [-SpacingBefore <OfficeLength>] [-SpacingAfter <OfficeLength>] [-KeepTogether] [-KeepWithNext] [-ColumnSeparatorColor <OfficeColor>] [-ColumnSeparatorWidth <OfficeLength>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a row of side-by-side PdfColumn blocks.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficePdf -Path .\TwoColumns.pdf {
    PdfRow {
        PdfColumn { PdfParagraph 'Left column' }
        PdfColumn { PdfParagraph 'Right column' }
    }
}
```


### EXAMPLE 2
```powershell
$services = @(
    [pscustomobject]@{ Service = 'Identity'; Owner = 'Platform'; Availability = 99.98; Incidents = 0; Status = 'Healthy' }
    [pscustomobject]@{ Service = 'Mail'; Owner = 'Messaging'; Availability = 99.71; Incidents = 2; Status = 'Watch' }
    [pscustomobject]@{ Service = 'File shares'; Owner = 'Infrastructure'; Availability = 99.95; Incidents = 1; Status = 'Healthy' }
    [pscustomobject]@{ Service = 'VPN'; Owner = 'Network'; Availability = 98.90; Incidents = 4; Status = 'At risk' }
)
New-OfficePdf -Path .\Reports\Ops-Dashboard.pdf {
    PdfHeading 'Operations dashboard'
    PdfRow -Gap 12pt -ColumnSeparatorColor TextMuted -KeepWithNext {
        PdfColumn {
            PdfHeading '99.6%' -Level 2
            PdfParagraph 'Average availability'
        }
        PdfColumn {
            PdfHeading '7' -Level 2
            PdfParagraph 'Incidents'
        }
        PdfColumn {
            PdfHeading '1' -Level 2 -Color Danger
            PdfParagraph 'Service at risk'
        }
    }
    PdfTable -InputObject $services
}
```

Builds three KPI columns separated by thin lines and keeps the row with the table that follows.

## PARAMETERS

### -ColumnSeparatorColor
Color of the rule drawn between columns.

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

### -ColumnSeparatorWidth
Width of the rule drawn between columns; 0.5pt by default.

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

### -Content
Block of Add-OfficePdfColumn commands.

```yaml
Type: ScriptBlock
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Live PDF document; omission uses the enclosing PDF content block.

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

### -Gap
Space between columns.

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

### -KeepTogether
Keep the row on one page.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -KeepWithNext
Keep the row on the same page as the content after it.

```yaml
Type: SwitchParameter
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
Document set only; inside a block the document is returned by New-OfficePdf.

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
Space after the row.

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
Space before the row.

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
