---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Resolve-OfficeWordRevision
## SYNOPSIS
Accepts or rejects filtered Word revisions and returns an operation report.

## SYNTAX
### Document (Default)
```powershell
Resolve-OfficeWordRevision -Action <WordRevisionOperationKind> [-Document <WordDocument>] [-Filter <WordRevisionFilter>] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Path
```powershell
Resolve-OfficeWordRevision [-Path] <string> -Action <WordRevisionOperationKind> -OutputPath <string> [-Filter <WordRevisionFilter>] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Resolve-OfficeWordRevision -LiteralPath <string> -Action <WordRevisionOperationKind> -OutputPath <string> [-Filter <WordRevisionFilter>] [-NoClobber] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Accepts or rejects filtered Word revisions and returns an operation report.

## EXAMPLES

### EXAMPLE 1
```powershell
$filter = New-OfficeWordRevisionFilter -Author 'Reviewer' -InContentControl
Resolve-OfficeWordRevision -Path .\Draft.docx -OutputPath .\Accepted.docx -Action Accept -Filter $filter
```

Applies only matching revisions, saves the result, and returns the matched revision report.

### EXAMPLE 2
```powershell
$filter = New-OfficeWordRevisionFilter -RevisionType RunFormatting
$report = Resolve-OfficeWordRevision -Path .\Drafts\Remote-Access-Policy.docx -OutputPath .\Drafts\Remote-Access-Policy-Formatting.docx -Action Accept -Filter $filter
$report
```

Accepts run formatting revisions and leaves text changes for the author to review.

## PARAMETERS

### -Action
Accept or reject matching revisions.

```yaml
Type: WordRevisionOperationKind
Parameter Sets: Document, Path, LiteralPath
Aliases: None
Possible values: Accept, Reject

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Open Word document instance.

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

### -Filter
Optional author, id, type, date, location, part, or container filter.

```yaml
Type: WordRevisionFilter
Parameter Sets: Document, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LiteralPath
Literal Word input file.

```yaml
Type: String
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -NoClobber
Refuse to replace an existing file at OutputPath. Without it the command replaces the file.

```yaml
Type: SwitchParameter
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -OutputPath
Output document path. Required for path input.

```yaml
Type: String
Parameter Sets: Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Return the mutated document after the operation.

```yaml
Type: SwitchParameter
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Path
Path to the Word document.

```yaml
Type: String
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `System.String`
- `OfficeIMO.Word.WordDocument`

## OUTPUTS

- `OfficeIMO.Word.WordRevisionOperationReport`

## RELATED LINKS

- None
