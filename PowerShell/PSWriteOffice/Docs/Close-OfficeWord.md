---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeWord
## SYNOPSIS
Closes one or more tracked Word documents without saving them.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeWord [[-Document] <WordDocument>] [<CommonParameters>]
```

### All
```powershell
Close-OfficeWord -All [<CommonParameters>]
```

## DESCRIPTION
Releases the native document and writes no output. Save changes explicitly with Save-OfficeWord before closing.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $doc = Open-OfficeWord -Path .\Report.docx
Save-OfficeWord -Document $doc -Path .\Report-final.docx
Close-OfficeWord -Document $doc
```

Saves updates to Report-final.docx, then releases the document.

### EXAMPLE 2
```powershell
PS> Close-OfficeWord
```

Closes the current tracked document when a document is not passed explicitly.

## PARAMETERS

### -All
Close all tracked documents for the current runspace.

```yaml
Type: SwitchParameter
Parameter Sets: All
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Word document to close; omission closes the current tracked document.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
