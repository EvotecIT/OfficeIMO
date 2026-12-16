---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Update-OfficePowerPointText
## SYNOPSIS
Replaces text in the selected slide or document, including tables by default.

## SYNTAX
### Document (Default)
```powershell
Update-OfficePowerPointText [-Pattern] <string> [-Replacement] <string> [-Document <PowerPointDocument>] [-Slide <PowerPointSlideSelector>] [-SimpleMatch] [-CaseSensitive] [-NoTables] [-IncludeNotes] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Uses the current slide inside PowerPointSlide and the current document inside an open document block. Pattern is a regular expression unless SimpleMatch is set, and matching ignores case unless CaseSensitive is set. Notes are included only with IncludeNotes.

## EXAMPLES

### EXAMPLE 1
```powershell
Open-OfficePowerPoint -Path .\Account-Review.pptx {
    Update-OfficePowerPointText '{{Customer}}' 'Northwind Traders' -SimpleMatch -IncludeNotes
}
```


### EXAMPLE 2
```powershell
$count = Update-OfficePowerPointText -Document $deck -Slide 2 -Pattern 'FY(\d\d)' -Replacement 'Fiscal $1' -NoTables -PassThru
```


## PARAMETERS

### -CaseSensitive
Use case-sensitive matching. Omission ignores case.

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

### -Document
Document to update or to resolve a one-based slide position against; omission uses the current block.

```yaml
Type: PowerPointDocument
Parameter Sets: Document
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -IncludeNotes
Include speaker notes in the replacement operation.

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

### -NoTables
Leave table cell text unchanged.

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

### -PassThru
Emit the object created or changed by the command.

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

### -Pattern
Regular expression to find, or literal text with -SimpleMatch.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Replacement
Replacement text; a regular-expression replacement may refer to captured groups such as $1. Null clears each match.

```yaml
Type: String
Parameter Sets: Document
Aliases: None
Possible values:

Required: True
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SimpleMatch
Match Pattern as literal text instead of a regular expression.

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

### -Slide
Native slide or one-based slide position; omission updates the current slide or whole document.

```yaml
Type: PowerPointSlideSelector
Parameter Sets: Document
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

- `OfficeIMO.PowerPoint.PowerPointDocument`

## OUTPUTS

- `System.Int32`

## RELATED LINKS

- None
