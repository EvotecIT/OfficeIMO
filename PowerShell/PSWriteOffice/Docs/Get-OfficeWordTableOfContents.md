---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordTableOfContents
## SYNOPSIS
Gets the table of contents of a document.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordTableOfContents [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordTableOfContents [-Path] <string[]> [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordTableOfContents -LiteralPath <string[]> [<CommonParameters>]
```

## DESCRIPTION
Gets the table of contents of a document.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordTableOfContents -Path .\Guides\IT-Handbook.docx
```

Returns the table of contents of the document, if it has one.

### EXAMPLE 2
```powershell
foreach ($file in Get-ChildItem -Path .\Guides -Filter *.docx) {
                $doc = Open-OfficeWord -LiteralPath $file.FullName
                if (Get-OfficeWordTableOfContents -Document $doc) {
                    Update-OfficeWordTableOfContents -Document $doc
                }
                Save-OfficeWord -Document $doc
                Close-OfficeWord -Document $doc
            }
```

Checks each guide and refreshes the table of contents only in the guides that have one.

## PARAMETERS

### -Document
Live Word document; omission uses the enclosing Word content block.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
Literal Word document paths, including FileInfo.FullName and provider PSPath.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: PSPath, FullName
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
Word document paths with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String[]`
- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordTableOfContents`

## RELATED LINKS

- None
