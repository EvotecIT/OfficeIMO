---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeEpubChapter
## SYNOPSIS
Projects chapters to searchable PowerShell objects.

## SYNTAX
### Default (Default)
```powershell
Get-OfficeEpubChapter [-Document <EpubPublication>] [<CommonParameters>]
```

## DESCRIPTION
Projects chapters to searchable PowerShell objects.

## EXAMPLES

### EXAMPLE 1
```powershell
$book | Get-OfficeEpubChapter | Select-Object Order, Title, Text
```


### EXAMPLE 2
```powershell
PS> $book = Open-OfficeEpub -Path .\Library\Policies.epub
Get-OfficeEpubChapter -Document $book |
    Where-Object Text -match 'retention' |
    Select-Object Order, Title
```

Finds the chapters that mention retention.

## PARAMETERS

### -Document
Gets or sets an explicit live document; omission uses the enclosing content block.

```yaml
Type: EpubPublication
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Epub.EpubPublication`

## OUTPUTS

- `OfficeIMO.Epub.EpubChapter`

## RELATED LINKS

- None
