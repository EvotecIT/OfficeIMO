---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficePdfAttachment
## SYNOPSIS
Adds an embedded file attachment to a generated PDF document.

## SYNTAX
### Context (Default)
```powershell
Add-OfficePdfAttachment [-Path] <string> [-Name <string>] [-MimeType <string>] [-Relationship <PdfAssociatedFileRelationship>] [-Description <string>] [<CommonParameters>]
```

### Document
```powershell
Add-OfficePdfAttachment [-Path] <string> -Document <PdfDocument> [-Name <string>] [-MimeType <string>] [-Relationship <PdfAssociatedFileRelationship>] [-Description <string>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds an embedded file attachment to a generated PDF document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $dataPath = '.\Examples\Documents\ServiceData.json'
Set-Content -Path $dataPath -Value '{ "service": "Directory", "status": "Healthy" }'
New-OfficePdf -Path .\Examples\Documents\PdfWithAttachment.pdf {
    Add-OfficePdfHeading -Text 'Service report'
    Add-OfficePdfAttachment -Path $dataPath -Name 'service-data.json' -MimeType 'application/json' -Description 'Source data used by the report.'
}
```

Embeds a supporting JSON file in the generated PDF.

### EXAMPLE 2
```powershell
PS> $sales = @(
    [pscustomobject]@{ Region = 'North'; Q1 = 1.42; Q2 = 1.55; Q3 = 1.71 }
    [pscustomobject]@{ Region = 'South'; Q1 = 0.98; Q2 = 1.04; Q3 = 1.12 }
    [pscustomobject]@{ Region = 'East'; Q1 = 1.21; Q2 = 1.18; Q3 = 1.36 }
    [pscustomobject]@{ Region = 'West'; Q1 = 1.65; Q2 = 1.79; Q3 = 1.88 }
)
$dataPath = '.\Reports\Q3-Sales.json'
$sales | ConvertTo-Json | Set-Content -Path $dataPath
New-OfficePdf -Path .\Reports\Q3-Sales.pdf {
    PdfHeading 'Q3 sales'
    PdfTable -InputObject $sales
    PdfAttachment $dataPath -Name 'q3-sales.json' -MimeType 'application/json' -Relationship Source -Description 'Data used for the tables in this report.'
}
```

Exports the data behind a report to JSON and embeds it as the source file, so readers can audit the numbers.

## PARAMETERS

### -Description
Optional human-readable attachment description.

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

### -MimeType
Optional MIME type for the embedded file.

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

### -Name
Optional embedded file name. The source file name is used when omitted.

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

### -PassThru
Accepted for compatibility. The replacement document is always emitted when -Document is used.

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

### -Path
File path to embed in the generated PDF.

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

### -Relationship
Associated-file relationship between the PDF and the embedded file.

```yaml
Type: PdfAssociatedFileRelationship
Parameter Sets: Context, Document
Aliases: None
Possible values: Unspecified, Source, Data, Alternative, Supplement, C2paManifest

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
