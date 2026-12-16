---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Update-OfficeWordText
## SYNOPSIS
Replaces text in a Word document.

## SYNTAX
### Context (Default)
```powershell
Update-OfficeWordText [-Pattern] <string> [-Replacement] <string> [-SimpleMatch] [-CaseSensitive] [-IncludeHyperlinkUri] [-IncludeHyperlinkAnchor] [-IncludeHyperlinkTooltip] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Document
```powershell
Update-OfficeWordText [-Pattern] <string> [-Replacement] <string> -Document <WordDocument> [-SimpleMatch] [-CaseSensitive] [-IncludeHyperlinkUri] [-IncludeHyperlinkAnchor] [-IncludeHyperlinkTooltip] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### Path
```powershell
Update-OfficeWordText [-Path] <string[]> [-Pattern] <string> [-Replacement] <string> [-SimpleMatch] [-CaseSensitive] [-IncludeHyperlinkUri] [-IncludeHyperlinkAnchor] [-IncludeHyperlinkTooltip] [-Show] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

### LiteralPath
```powershell
Update-OfficeWordText [-Pattern] <string> [-Replacement] <string> -LiteralPath <string[]> [-SimpleMatch] [-CaseSensitive] [-IncludeHyperlinkUri] [-IncludeHyperlinkAnchor] [-IncludeHyperlinkTooltip] [-Show] [-PassThru] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Supports direct document objects, file paths, and the active DSL document. Body, table, header, footer and note text,
including hyperlink display text, is always searched; hyperlink addresses, anchors (with the bookmarks they point to) and
screen tips are updated when requested.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> $count = $doc | Update-OfficeWordText -Pattern 'FY24' -Replacement 'FY25' -SimpleMatch -PassThru
```

Updates matching text in the loaded document and returns the number of replacements.

### EXAMPLE 2
```powershell
PS> Update-OfficeWordText -Path .\Report.docx -Pattern 'old\.example\.com' -Replacement 'new.example.com' -IncludeHyperlinkUri
```

Loads the document, updates matching hyperlink URLs, saves the file, and closes it.

## PARAMETERS

### -CaseSensitive
Use case-sensitive matching. Omission ignores case.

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
Document to update.

```yaml
Type: WordDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -IncludeHyperlinkAnchor
Also replace hyperlink anchors and the names of the bookmarks they point to.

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

### -IncludeHyperlinkTooltip
Also replace hyperlink tooltips.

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

### -IncludeHyperlinkUri
Also replace hyperlink addresses. A replacement that does not form a valid URI leaves that address unchanged.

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

### -LiteralPath
Literal input files, including FileInfo.FullName.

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

### -PassThru
Emit the object created or changed by the command.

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

### -Path
Path to the .docx file to update in place.

```yaml
Type: String[]
Parameter Sets: Path
Aliases: InputPath, FilePath
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Pattern
Regular expression to find, or literal text with -SimpleMatch.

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

### -Replacement
Replacement text; a regular-expression replacement may refer to captured groups such as $1.

```yaml
Type: String
Parameter Sets: Context, Document, Path, LiteralPath
Aliases: None
Possible values:

Required: True
Position: 2
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Show
Open the file after saving when using -Path.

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

### -SimpleMatch
Match Pattern as literal text instead of a regular expression.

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

- `OfficeIMO.Word.WordDocument`
- `System.String[]`

## OUTPUTS

- `System.Int32`

## RELATED LINKS

- None
