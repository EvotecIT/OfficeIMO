---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeEpubDocumentProperty
## SYNOPSIS
Gets the primary title, author and language of an EPUB publication.

## SYNTAX
### __AllParameterSets
```powershell
Get-OfficeEpubDocumentProperty [-Document <EpubPublication>] [<CommonParameters>]
```

## DESCRIPTION
The properties match the parameters of Set-OfficeEpubDocumentProperty.

## EXAMPLES

### EXAMPLE 1
```powershell
$book | Get-OfficeEpubDocumentProperty
```


### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Library -Filter *.epub | ForEach-Object {
                $book = Open-OfficeEpub -LiteralPath $_.FullName
                if (-not ($book | Get-OfficeEpubDocumentProperty).Language) { $_.Name }
                Close-OfficeEpub -Document $book
            }
```


## PARAMETERS

### -Document
Gets or sets an explicit live document; omission uses the enclosing content block.

```yaml
Type: EpubPublication
Parameter Sets: __AllParameterSets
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

- `PSWriteOffice.Models.OfficeEpubDocumentPropertyInfo`: The primary metadata of an EPUB publication, named as the parameters of Set-OfficeEpubDocumentProperty.

## RELATED LINKS

- None
