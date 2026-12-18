---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordShape
## SYNOPSIS
Gets shapes from a document, section or paragraph.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordShape [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordShape [-Path] <string[]> [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordShape -LiteralPath <string[]> [<CommonParameters>]
```

### Section
```powershell
Get-OfficeWordShape -Section <WordSection> [<CommonParameters>]
```

### Paragraph
```powershell
Get-OfficeWordShape -Paragraph <WordParagraph> [<CommonParameters>]
```

## DESCRIPTION
Gets shapes from a document, section or paragraph.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordShape -Path .\Reports\Service-Health.docx
```

Returns every shape in the report.

### EXAMPLE 2
```powershell
$doc = Open-OfficeWord -Path .\Reports\Service-Health.docx -ReadOnly
$index = 0
foreach ($section in Get-OfficeWordSection -Document $doc) {
    $index++
    [pscustomobject]@{ Section = $index; Shapes = @(Get-OfficeWordShape -Section $section).Count }
}
Close-OfficeWord -Document $doc
```

Reads each section of an opened document and reports how many shapes it holds.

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

### -Paragraph
Limits the results to this paragraph.

```yaml
Type: WordParagraph
Parameter Sets: Paragraph
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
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

### -Section
Limits the results to this section.

```yaml
Type: WordSection
Parameter Sets: Section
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

- `System.String[]`
- `OfficeIMO.Word.WordDocument`
- `OfficeIMO.Word.WordSection`
- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordShape`

## RELATED LINKS

- None
