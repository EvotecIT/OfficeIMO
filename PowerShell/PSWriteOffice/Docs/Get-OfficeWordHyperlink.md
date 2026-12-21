---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordHyperlink
## SYNOPSIS
Gets hyperlinks, filtered by text, URL or bookmark anchor.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordHyperlink [-Text <string[]>] [-Uri <string[]>] [-Anchor <string[]>] [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordHyperlink [-Path] <string[]> [-Text <string[]>] [-Uri <string[]>] [-Anchor <string[]>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordHyperlink -LiteralPath <string[]> [-Text <string[]>] [-Uri <string[]>] [-Anchor <string[]>] [<CommonParameters>]
```

### Section
```powershell
Get-OfficeWordHyperlink -Section <WordSection> [-Text <string[]>] [-Uri <string[]>] [-Anchor <string[]>] [<CommonParameters>]
```

### Paragraph
```powershell
Get-OfficeWordHyperlink -Paragraph <WordParagraph> [-Text <string[]>] [-Uri <string[]>] [-Anchor <string[]>] [<CommonParameters>]
```

## DESCRIPTION
Gets hyperlinks, filtered by text, URL or bookmark anchor.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordHyperlink -Path .\Guides\IT-Handbook.docx
```

Returns every hyperlink with its text and target.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Guides -Filter *.docx |
                Get-OfficeWordHyperlink |
                Where-Object { $_.Uri -and $_.Uri.Host -eq 'intranet.contoso.local' } |
                Select-Object -Property Text, Uri
```

Lists the links that still point to the old intranet across all guides.

## PARAMETERS

### -Anchor
Bookmark anchor filter for internal links; wildcards are supported.

```yaml
Type: String[]
Parameter Sets: Document, Path, LiteralPath, Section, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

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

### -Text
Display text filter; wildcards are supported.

```yaml
Type: String[]
Parameter Sets: Document, Path, LiteralPath, Section, Paragraph
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Uri
Wildcard patterns matched against the hyperlink address.

```yaml
Type: String[]
Parameter Sets: Document, Path, LiteralPath, Section, Paragraph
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

- `System.String[]`
- `OfficeIMO.Word.WordDocument`
- `OfficeIMO.Word.WordSection`
- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordHyperlink`

## RELATED LINKS

- None
