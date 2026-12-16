---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeEpubDocumentProperty
## SYNOPSIS
Updates the primary title, language or creator through the package model.

## SYNTAX
### Default (Default)
```powershell
Set-OfficeEpubDocumentProperty [-Title <string>] [-Language <string>] [-Author <string>] [-PassThru] [-Document <EpubPublication>] [<CommonParameters>]
```

## DESCRIPTION
Updates the primary title, language or creator through the package model.

## EXAMPLES

### EXAMPLE 1
```powershell
$book | Set-OfficeEpubDocumentProperty -Title "Operations handbook"
```


### EXAMPLE 2
```powershell
PS> Get-ChildItem -Path .\Library -Filter *.epub | ForEach-Object {
                $book = Open-OfficeEpub -LiteralPath $_.FullName
                Set-OfficeEpubDocumentProperty -Document $book -Language en-GB -Author 'Evotec Documentation'
                Save-OfficeEpub -Document $book
            }
```

Sets the language and author on every book in a folder and saves each one.

## PARAMETERS

### -Author
New primary author.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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

### -Language
New BCP 47 language.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the created or changed object.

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

### -Title
New primary title.

```yaml
Type: String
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

- `OfficeIMO.Epub.EpubPublication`

## OUTPUTS

- `OfficeIMO.Epub.EpubPublication`

## RELATED LINKS

- None
