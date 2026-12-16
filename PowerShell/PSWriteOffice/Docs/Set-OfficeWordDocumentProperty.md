---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeWordDocumentProperty
## SYNOPSIS
Sets a built-in or custom document property on a Word document.

## SYNTAX
### Default (Default)
```powershell
Set-OfficeWordDocumentProperty [-Name] <string> [[-Value] <Object>] [-Document <WordDocument>] [-Custom] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Sets a built-in or custom document property on a Word document.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> New-OfficeWord -Path .\QuarterlyReport.docx {
    Set-OfficeWordDocumentProperty -Name Title -Value 'Quarterly Report'
    Set-OfficeWordDocumentProperty -Name ReleaseStatus -Value 'Approved' -Custom
    Add-OfficeWordParagraph -Text 'Approved quarterly report'
}
Get-OfficeWordDocumentProperty -Path .\QuarterlyReport.docx -Name Title, ReleaseStatus
```

Writes document metadata during composition and reads it back for proof.

### EXAMPLE 2
```powershell
PS> Get-ChildItem -Path .\Reports\Q3 -Filter *.docx | Open-OfficeWord {
                Set-OfficeWordDocumentProperty -Name Subject -Value 'Q3 2026 reporting'
                Set-OfficeWordDocumentProperty -Name ReleaseStatus -Value 'Approved' -Custom
                Set-OfficeWordDocumentProperty -Name ReviewedOn -Value (Get-Date) -Custom
            }
```

Sets built-in and custom properties on each report so a document library can filter them.

## PARAMETERS

### -Custom
Treat the property as a custom document property.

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

### -Document
Document to update when provided explicitly.

```yaml
Type: WordDocument
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Name
Property name to update.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the updated document.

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

### -Value
Property value.

```yaml
Type: Object
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordDocument`

## RELATED LINKS

- None
