---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordBookmark
## SYNOPSIS
Gets bookmarks, optionally by name (wildcards).

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordBookmark [-Name <string[]>] [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordBookmark [-Path] <string[]> [-Name <string[]>] [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordBookmark -LiteralPath <string[]> [-Name <string[]>] [<CommonParameters>]
```

## DESCRIPTION
Gets bookmarks, optionally by name (wildcards).

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordBookmark -Path .\Reports\Infrastructure-Review.docx
```

Returns every bookmark in the document.

### EXAMPLE 2
```powershell
$bookmarks = Get-OfficeWordBookmark -Path .\Reports\Infrastructure-Review.docx -Name 'Appendix*'
if (-not $bookmarks) {
    Write-Warning 'The review has no appendix bookmarks.'
}
```

Looks up bookmarks by wildcard before a script links to them.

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

### -Name
Bookmark name filter; wildcards are supported.

```yaml
Type: String[]
Parameter Sets: Document, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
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

- `OfficeIMO.Word.WordBookmark`

## RELATED LINKS

- None
