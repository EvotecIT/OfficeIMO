---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Remove-OfficeWordTableOfContents
## SYNOPSIS
Removes the table of contents from a Word document.

## SYNTAX
### Default (Default)
```powershell
Remove-OfficeWordTableOfContents [-Document <WordDocument>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Removes the table of contents from a Word document.

## EXAMPLES

### EXAMPLE 1
```powershell
$doc = Open-OfficeWord -Path .\Report.docx
$doc | Remove-OfficeWordTableOfContents -PassThru |
    Save-OfficeWord -Path .\Report-NoToc.docx
```

Removes the TOC from an OfficeIMO document object and saves the changed document to a new file.

### EXAMPLE 2
```powershell
Copy-Item -Path .\Guides\IT-Handbook.docx -Destination .\Wiki\IT-Handbook.docx
            $doc = Open-OfficeWord -Path .\Wiki\IT-Handbook.docx
            $doc | Remove-OfficeWordTableOfContents
            Save-OfficeWord -Document $doc
            Close-OfficeWord -Document $doc
            Convert-OfficeDocument -Path .\Wiki\IT-Handbook.docx -To Markdown -OutputPath .\Wiki\it-handbook.md
```

Removes the table of contents from a copy of the handbook and converts it to Markdown, where the wiki builds its own navigation.

## PARAMETERS

### -Document
Document to modify when provided explicitly.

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

### -PassThru
Emit the document after removal.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordDocument`

## RELATED LINKS

- None
