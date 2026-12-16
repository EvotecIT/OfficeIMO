---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfPageBreak
## SYNOPSIS
Adds a page break to a PDF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfPageBreak [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfPageBreak -Document <PdfDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a page break to a PDF document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficePdf -Path .\Examples\Documents\PdfPageBreak.pdf {
    Add-OfficePdfHeading -Text 'Service review'
    Add-OfficePdfParagraph -Text 'Summary content stays on the first page.'
    Add-OfficePdfPageBreak
    Add-OfficePdfHeading -Text 'Appendix' -Level 2
}
```

Forces the appendix section to begin on the next page.

### EXAMPLE 2
```powershell
PS> $sales = @(
    [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
    [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
    [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
    [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
)
New-OfficePdf -Path .\Reports\Regional-Sales.pdf {
    for ($i = 0; $i -lt $sales.Count; $i++) {
        PdfHeading "$($sales[$i].Region) region"
        PdfTable -InputObject $sales[$i]
        if ($i -lt $sales.Count - 1) {
            PdfPageBreak
        }
    }
}
```

Writes one page per region from data, breaking between regions but not after the last one.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Pdf.PdfDocument`

## OUTPUTS

- `OfficeIMO.Pdf.PdfDocument`

## RELATED LINKS

- None
