---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Update-OfficeRtfText
## SYNOPSIS
Replaces visible text in RTF documents and returns how many matches were replaced.

## SYNTAX
### Context (Default)
```powershell
Update-OfficeRtfText [-Pattern] <string> [-Replacement] <string> [-SimpleMatch] [-CaseSensitive] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Document
```powershell
Update-OfficeRtfText [-Pattern] <string> [-Replacement] <string> -Document <RtfDocument> [-SimpleMatch] [-CaseSensitive] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Path
```powershell
Update-OfficeRtfText [-Pattern] <string> [-Replacement] <string> -Path <string[]> [-SimpleMatch] [-CaseSensitive] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Update-OfficeRtfText [-Pattern] <string> [-Replacement] <string> -LiteralPath <string[]> [-SimpleMatch] [-CaseSensitive] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
The pattern is a regular expression unless -SimpleMatch is used; the replacement may refer to captured groups such as $1.
Matching ignores case unless -CaseSensitive is used, and a match does not span paragraphs.
A file given by -Path is edited in place and keeps the RTF it does not change, including content the document model does not represent.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Update-OfficeRtfText -Path .\Status.rtf -Pattern Draft -Replacement Final -SimpleMatch
```


### EXAMPLE 2
```powershell
PS> Open-OfficeRtf -Path .\Notes.rtf {
    Update-OfficeRtfText -Pattern 'TICKET-(\d+)' -Replacement '#$1' -CaseSensitive
}
```


## PARAMETERS

### -CaseSensitive
Match case. Without it, matching ignores case.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Path, LiteralPath
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
RTF document to change. Omission uses the document of the enclosing New-OfficeRtf or Open-OfficeRtf block.

```yaml
Type: RtfDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -LiteralPath
Literal RTF files to edit in place; accepts FileInfo.FullName and provider PSPath from the pipeline.

```yaml
Type: String[]
Parameter Sets: LiteralPath
Aliases: FullName, PSPath
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByPropertyName)
Accept wildcard characters: False
```

### -Path
RTF files to edit in place, with FileSystem wildcard expansion.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: True
```

### -Pattern
Regular expression to find, or literal text with -SimpleMatch.

```yaml
Type: String
Parameter Sets: Context, Document, Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Replacement
Replacement text. Without -SimpleMatch it may refer to captured groups, such as $1.

```yaml
Type: String
Parameter Sets: Context, Document, Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SimpleMatch
Match the pattern as literal text instead of a regular expression.

```yaml
Type: SwitchParameter
Parameter Sets: Context, Document, Path, LiteralPath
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

- `System.String`

## OUTPUTS

- `System.Int32`

## RELATED LINKS

- None
