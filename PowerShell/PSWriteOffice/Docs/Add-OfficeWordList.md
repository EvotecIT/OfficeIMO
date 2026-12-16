---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordList
## SYNOPSIS
Starts a list inside the current section or paragraph anchor.

## SYNTAX
### Content (Default)
```powershell
Add-OfficeWordList [[-Content] <scriptblock>] [-Style <WordListStyle>] [-Numbered] [-PassThru] [<CommonParameters>]
```

### Items
```powershell
Add-OfficeWordList [-Items] <string[]> [-Style <WordListStyle>] [-Numbered] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Creates a temporary anchor paragraph, spawns an OfficeIMO list, and runs child WordListItem commands.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> Add-OfficeWordList -Style 'Numbered' { Add-OfficeWordListItem -Text 'Plan'; Add-OfficeWordListItem -Text 'Execute' }
```

Creates a numbered list with two steps.

### EXAMPLE 2
```powershell
PS> $steps = Import-Csv -Path .\Data\Failover-Steps.csv

New-OfficeWord -Path .\Runbooks\SQL-Failover.docx {
    WordHeading 'SQL failover runbook'
    WordList -Numbered {
        foreach ($step in $steps) {
            WordListItem {
                WordText "$($step.Action) on "
                WordText $step.Server -Bold
            }
        }
    }
}
```

Turns a runbook step list into a numbered list with the system name in bold.

## PARAMETERS

### -Content
Scriptblock executed within the list scope.

```yaml
Type: ScriptBlock
Parameter Sets: Content
Aliases: None
Possible values:

Required: False
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Items
Plain list items.

```yaml
Type: String[]
Parameter Sets: Items
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Numbered
Use the native numbered list style.

```yaml
Type: SwitchParameter
Parameter Sets: Content, Items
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
Parameter Sets: Content, Items
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Style
Built-in list style or custom numbering scheme.

```yaml
Type: WordListStyle
Parameter Sets: Content, Items
Aliases: None
Possible values: Bulleted, ArticleSections, Headings111, HeadingIA1, Chapters, BulletedChars, Heading1ai, Headings111Shifted, LowerLetterWithBracket, LowerLetterWithDot, UpperLetterWithDot, UpperLetterWithBracket, Custom, Numbered

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `None`

## OUTPUTS

- `OfficeIMO.Word.WordList`

## RELATED LINKS

- None
