---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordEquation
## SYNOPSIS
Adds an Office Math equation to a Word document or paragraph.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeWordEquation [-Omml] <string> [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeWordEquation [-Omml] <string> -Document <WordDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Accepts OMML and keeps conversion/parsing outside the cmdlet.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $omml = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>x+1</m:t></m:r></m:oMath>'
New-OfficeWord -Path .\Formula.docx {
    Add-OfficeWordParagraph -Text 'The following expression is stored as Office Math.'
    Add-OfficeWordEquation -Omml $omml
}
```

Inserts prebuilt OMML into the current document; conversion to OMML is intentionally outside the cmdlet.

### EXAMPLE 2
```powershell
PS> $omml = '<m:oMath xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math"><m:r><m:t>C=S×(1+g)^n</m:t></m:r></m:oMath>'
$doc = Open-OfficeWord -Path .\Reports\Capacity-Plan.docx
Add-OfficeWordParagraph -Document $doc -Text 'Projected capacity C for current size S, monthly growth g and n months:'
Add-OfficeWordEquation -Document $doc -Omml $omml
Save-OfficeWord -Document $doc
Close-OfficeWord -Document $doc
```

Explains a storage growth estimate and stores the formula as editable Office Math in a live document.

## PARAMETERS

### -Document
Document to receive a new equation paragraph.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Omml
Office Math Markup Language content.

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

### -Paragraph
Paragraph to receive the equation.

```yaml
Type: WordParagraph
Parameter Sets: Context
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the equation paragraph.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordParagraph`
- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordParagraph`

## RELATED LINKS

- None
