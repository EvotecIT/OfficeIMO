---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordTabStop
## SYNOPSIS
Adds a tab stop to a Word paragraph.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordTabStop [-Position] <OfficeLength> [-Paragraph <WordParagraph>] [-Alignment <WordTabAlignment>] [-Leader <WordTabLeader>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Thin wrapper over OfficeIMO.Word paragraph tab stops.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeWordParagraph { Add-OfficeWordTabStop -Position 3in -Alignment Decimal -Leader Dot }
```

Adds a decimal tab stop at three inches.

### EXAMPLE 2
```powershell
PS> $agenda = @(
    [pscustomobject]@{ Session = 'Welcome and goals'; Time = '09:00' }
    [pscustomobject]@{ Session = 'Platform roadmap'; Time = '09:30' }
    [pscustomobject]@{ Session = 'Security review'; Time = '11:00' }
)

New-OfficeWord -Path .\Events\Planning-Day.docx {
    WordHeading 'Planning day agenda'
    foreach ($item in $agenda) {
        WordParagraph {
            WordTabStop -Position 15cm -Alignment Right -Leader Dot
            WordText "$($item.Session)`t$($item.Time)"
        }
    }
}
```

Uses a dot leader and one tab stop per paragraph to align session times.

## PARAMETERS

### -Alignment
Tab alignment.

```yaml
Type: WordTabAlignment
Parameter Sets: Default
Aliases: None
Possible values: Clear, Left, Start, Center, Right, End, Decimal, Bar, Number

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Leader
Leader character.

```yaml
Type: WordTabLeader
Parameter Sets: Default
Aliases: None
Possible values: None, Dot, Hyphen, Underscore, Heavy, MiddleDot

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Paragraph
Paragraph to update.

```yaml
Type: WordParagraph
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -PassThru
Emit the created tab stop.

```yaml
Type: SwitchParameter
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Position
Tab position; numbers mean points.

```yaml
Type: OfficeLength
Parameter Sets: Default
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

- `OfficeIMO.Word.WordParagraph`

## OUTPUTS

- `OfficeIMO.Word.WordTabStop`

## RELATED LINKS

- None
