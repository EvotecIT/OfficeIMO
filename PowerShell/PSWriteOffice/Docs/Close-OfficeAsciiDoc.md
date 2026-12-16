---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeAsciiDoc
## SYNOPSIS
Closes a live AsciiDoc document without saving it.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeAsciiDoc -Document <AsciiDocDocument> [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Closes a live AsciiDoc document without saving it.

## EXAMPLES

### EXAMPLE 1
```powershell
$document = Open-OfficeAsciiDoc -Path ./notes.adoc
$document.Blocks.Count
$document | Close-OfficeAsciiDoc
```


### EXAMPLE 2
```powershell
PS> Close-OfficeAsciiDoc -Document $document
```

Closes the object returned by Open-OfficeAsciiDoc.

## PARAMETERS

### -Document
Document to close.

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

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.AsciiDoc.AsciiDocDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
