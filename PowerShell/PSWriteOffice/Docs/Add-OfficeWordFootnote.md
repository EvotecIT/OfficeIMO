---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordFootnote
## SYNOPSIS
Adds a footnote reference to a Word paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordFootnote [-Text] <string> [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds a footnote reference to a Word paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
Add-OfficeWordParagraph -Content { WordText 'Service availability'; Add-OfficeWordFootnote -Text 'Measured from successful health probes.' }
```

Creates a footnote reference on the current paragraph.

### EXAMPLE 2
```powershell
New-OfficeWord -Path .\Reports\Q3-Summary.docx {
    WordHeading 'Q3 summary'
    WordParagraph {
        WordText 'Ticket volume fell 8%'
        WordFootnote 'Service desk reporting, July-September 2026.'
        WordText ' while first-contact resolution reached 74%.'
        WordFootnote 'Customer survey, 1,240 responses.'
    }
}
```

Attaches a source note to each metric so readers can trace every figure.

## PARAMETERS

### -Paragraph
Paragraph to receive the footnote reference.

```yaml
Type: WordParagraph
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the created footnote paragraph.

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

### -Text
Footnote text.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordParagraph`

## RELATED LINKS

- None
