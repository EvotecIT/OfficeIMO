---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordEndnote
## SYNOPSIS
Gets endnotes of a document or section.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordEndnote [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordEndnote [-Path] <string[]> [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordEndnote -LiteralPath <string[]> [<CommonParameters>]
```

### Section
```powershell
Get-OfficeWordEndnote -Section <WordSection> [<CommonParameters>]
```

## DESCRIPTION
Gets endnotes of a document or section.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordEndnote -Path .\Policies\Remote-Access.docx
```

Returns the endnotes of the document.

### EXAMPLE 2
```powershell
Get-ChildItem -Path .\Policies -Filter *.docx |
                Get-OfficeWordEndnote |
                Select-Object -Property ReferenceId, Text
```

Lists the endnote text of every policy in a folder to check the cited standards.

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

## OUTPUTS

- `PSWriteOffice.Services.Word.WordNoteInfo`: Describes a Word footnote or endnote in a document-safe snapshot.

## RELATED LINKS

- None
