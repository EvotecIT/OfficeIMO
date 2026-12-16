---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Close-OfficeIWork
## SYNOPSIS
Closes an iWork document that Open-OfficeIWork returned.

## SYNTAX
### Document (Default)
```powershell
Close-OfficeIWork -Document <IWorkDocument> [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Closes an iWork document that Open-OfficeIWork returned.

## EXAMPLES

### EXAMPLE 1
```powershell
$source = Open-OfficeIWork -Path .\Quarterly.numbers
$source.ReadNumbers().Sheets | Select-Object Name
$source | Close-OfficeIWork
```


### EXAMPLE 2
```powershell
PS> Close-OfficeIWork -Document $source
```

Closes the object returned by Open-OfficeIWork.

## PARAMETERS

### -Document
Document to close.

```yaml
Type: IWorkDocument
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

- `OfficeIMO.IWork.IWorkDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
