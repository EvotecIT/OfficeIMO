---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordEndnote
## SYNOPSIS
Adds an endnote reference to a Word paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordEndnote [-Text] <string> [-Paragraph <WordParagraph>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds an endnote reference to a Word paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
Add-OfficeWordParagraph -Content { WordText 'Appendix reference'; Add-OfficeWordEndnote -Text 'Full calculation appears in the appendix.' }
```

Creates an endnote reference on the current paragraph.

### EXAMPLE 2
```powershell
New-OfficeWord -Path .\Policies\Remote-Access.docx {
    WordHeading 'Remote access policy'
    WordParagraph {
        WordText 'All remote sessions require multi-factor authentication.'
        WordEndnote 'ISO/IEC 27001:2022, control 8.5.'
    }
    WordParagraph {
        WordText 'Session logs are kept for 400 days.'
        WordEndnote 'Records retention schedule RR-12.'
    }
}
```

Keeps the policy text clean by moving each standard reference to the endnotes.

## PARAMETERS

### -Paragraph
Paragraph to receive the endnote reference.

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
Emit the created endnote paragraph.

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
Endnote text.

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
