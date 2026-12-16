---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeLatex
## SYNOPSIS
Closes a live LaTeX document without saving it.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeLatex -Document <LatexDocument> [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Closes a live LaTeX document without saving it.

## EXAMPLES

### EXAMPLE 1
```powershell
$document = Open-OfficeLatex -Path ./paper.tex
$document.Diagnostics
$document | Close-OfficeLatex
```


### EXAMPLE 2
```powershell
PS> Close-OfficeLatex -Document $document
```

Closes the object returned by Open-OfficeLatex.

## PARAMETERS

### -Document
Document to close.

```yaml
Type: LatexDocument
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

- `OfficeIMO.Latex.LatexDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
