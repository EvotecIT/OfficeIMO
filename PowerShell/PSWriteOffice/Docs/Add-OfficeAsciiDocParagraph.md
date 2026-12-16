---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeAsciiDocParagraph
## SYNOPSIS
Appends a paragraph to an AsciiDoc document. Text that would start another block, such as a heading marker, stays paragraph text.

## SYNTAX
### Context (Default)
```powershell
Add-OfficeAsciiDocParagraph [-Text] <string> [-PassThru] [<CommonParameters>]
```

### Document
```powershell
Add-OfficeAsciiDocParagraph [-Text] <string> -Document <AsciiDocDocument> [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Appends a paragraph to an AsciiDoc document. Text that would start another block, such as a heading marker, stays paragraph text.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeAsciiDoc -Path ./notes.adoc { AsciiDocParagraph 'Run *Install-Module* first.' }
```


### EXAMPLE 2
```powershell
PS> New-OfficeAsciiDoc -Path ./review.adoc {
    AsciiDocHeading 'Release review' -Level 2
    AsciiDocParagraph 'The build passed.'
    AsciiDocParagraph 'The operations team will review the rollout date.'
}
```

Writes two paragraphs under the review heading.

## PARAMETERS

### -Document
Document to change. Omission uses the document of the enclosing New-OfficeAsciiDoc or Open-OfficeAsciiDoc block.

```yaml
Type: AsciiDocDocument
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
Return the added paragraph block.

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

### -Text
Paragraph text, with AsciiDoc inline markup.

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

- `OfficeIMO.AsciiDoc.AsciiDocDocument`

## OUTPUTS

- `System.Void`
- `OfficeIMO.AsciiDoc.AsciiDocBlock`

## RELATED LINKS

- None
