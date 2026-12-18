---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Get-OfficeWordReview
## SYNOPSIS
Reports comments, threads, tracked revisions and unsupported review metadata.

## SYNTAX
### Document (Default)
```powershell
Get-OfficeWordReview [-Document <WordDocument>] [<CommonParameters>]
```

### Path
```powershell
Get-OfficeWordReview [-Path] <string[]> [<CommonParameters>]
```

### LiteralPath
```powershell
Get-OfficeWordReview -LiteralPath <string[]> [<CommonParameters>]
```

## DESCRIPTION
Reports comments, threads, tracked revisions and unsupported review metadata.

## EXAMPLES

### EXAMPLE 1
```powershell
Get-OfficeWordReview -Path .\Drafts\Remote-Access-Policy.docx
```

Returns the comments, threads and revisions of a draft without changing it.

### EXAMPLE 2
```powershell
$review = Get-OfficeWordReview -Path .\Drafts\Remote-Access-Policy.docx
$review.Revisions |
    Group-Object -Property Author |
    Sort-Object -Property Count -Descending |
    Select-Object -Property Name, Count
```

Counts the tracked revisions per reviewer before the policy goes to sign-off.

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

- `OfficeIMO.Word.WordReviewReport`

## RELATED LINKS

- None
