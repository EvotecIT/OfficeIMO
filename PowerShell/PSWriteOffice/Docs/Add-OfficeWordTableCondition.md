---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Add-OfficeWordTableCondition
## SYNOPSIS
Attaches conditional formatting logic to the current table.

## SYNTAX
### Default (Default)
```powershell
Add-OfficeWordTableCondition [-FilterScript] <scriptblock> [-TableStyle <WordTableStyle>] [-BackgroundColor <OfficeColor>] [-Column <string>] [-Color <OfficeColor>] [-Bold] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Evaluates each data row via -FilterScript ($_ holds the original object) and optionally changes the table style or row shading.

## EXAMPLES

### EXAMPLE 1
```powershell
PS> WordTableCondition -FilterScript { $_.Qty -gt 10 } -BackgroundColor '#fff4d6'
```

Applies a light highlight when the quantity column exceeds 10.

### EXAMPLE 2
```powershell
PS> $sales = @(
    [pscustomobject]@{ Region = 'North'; Target = 120000; Actual = 131500 }
    [pscustomobject]@{ Region = 'South'; Target = 95000; Actual = 94100 }
    [pscustomobject]@{ Region = 'East'; Target = 110000; Actual = 82300 }
    [pscustomobject]@{ Region = 'West'; Target = 105000; Actual = 106200 }
)

New-OfficeWord -Path .\Reports\Q3-Sales.docx {
    WordHeading 'Q3 sales by region'
    WordTable -InputObject $sales {
        WordTableCondition { $_.Actual -ge $_.Target * 1.05 } -BackgroundColor Success
        WordTableCondition { $_.Actual -lt $_.Target * 0.9 } -BackgroundColor Danger
        WordTableCondition { $_.Actual -lt $_.Target -and $_.Actual -ge $_.Target * 0.9 } -BackgroundColor '#FEF3C7'
    }
}
```

Applies several conditions in order so each region row shows whether it beat, met or missed target.

## PARAMETERS

### -BackgroundColor
Row highlight color applied when the predicate matches.

```yaml
Type: OfficeColor
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Bold
Enable or explicitly disable bold on matching cells.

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

### -Color
Text color on matching cells.

```yaml
Type: OfficeColor
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Column
Header name of a single target column; omission targets the whole row.

```yaml
Type: String
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FilterScript
Predicate executed per data row (uses $_).

```yaml
Type: ScriptBlock
Parameter Sets: Default
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emit the object created or changed by the command.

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

### -TableStyle
Optional table style applied when the predicate matches.

```yaml
Type: WordTableStyle
Parameter Sets: Default
Aliases: None
Possible values: TableNormal, TableGrid, PlainTable1, PlainTable2, PlainTable3, PlainTable4, PlainTable5, GridTable1Light, GridTable1LightAccent1, GridTable1LightAccent2, GridTable1LightAccent3, GridTable1LightAccent4, GridTable1LightAccent5, GridTable1LightAccent6, GridTable2, GridTable2Accent1, GridTable2Accent2, GridTable2Accent3, GridTable2Accent4, GridTable2Accent5, GridTable2Accent6, GridTable3, GridTable3Accent1, GridTable3Accent2, GridTable3Accent3, GridTable3Accent4, GridTable3Accent5, GridTable3Accent6, GridTable4, GridTable4Accent1, GridTable4Accent2, GridTable4Accent3, GridTable4Accent4, GridTable4Accent5, GridTable4Accent6, GridTable5Dark, GridTable5DarkAccent1, GridTable5DarkAccent2, GridTable5DarkAccent3, GridTable5DarkAccent4, GridTable5DarkAccent5, GridTable5DarkAccent6, GridTable6Colorful, GridTable6ColorfulAccent1, GridTable6ColorfulAccent2, GridTable6ColorfulAccent3, GridTable6ColorfulAccent4, GridTable6ColorfulAccent5, GridTable6ColorfulAccent6, GridTable7Colorful, GridTable7ColorfulAccent1, GridTable7ColorfulAccent2, GridTable7ColorfulAccent3, GridTable7ColorfulAccent4, GridTable7ColorfulAccent5, GridTable7ColorfulAccent6, ListTable1Light, ListTable1LightAccent1, ListTable1LightAccent2, ListTable1LightAccent3, ListTable1LightAccent4, ListTable1LightAccent5, ListTable1LightAccent6, ListTable2, ListTable2Accent1, ListTable2Accent2, ListTable2Accent3, ListTable2Accent4, ListTable2Accent5, ListTable2Accent6, ListTable3, ListTable3Accent1, ListTable3Accent2, ListTable3Accent3, ListTable3Accent4, ListTable3Accent5, ListTable3Accent6, ListTable4, ListTable4Accent1, ListTable4Accent2, ListTable4Accent3, ListTable4Accent4, ListTable4Accent5, ListTable4Accent6, ListTable5Dark, ListTable5DarkAccent1, ListTable5DarkAccent2, ListTable5DarkAccent3, ListTable5DarkAccent4, ListTable5DarkAccent5, ListTable5DarkAccent6, ListTable6Colorful, ListTable6ColorfulAccent1, ListTable6ColorfulAccent2, ListTable6ColorfulAccent3, ListTable6ColorfulAccent4, ListTable6ColorfulAccent5, ListTable6ColorfulAccent6, ListTable7Colorful, ListTable7ColorfulAccent1, ListTable7ColorfulAccent2, ListTable7ColorfulAccent3, ListTable7ColorfulAccent4, ListTable7ColorfulAccent5, ListTable7ColorfulAccent6, OfficeIMOModern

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

- `OfficeIMO.Word.WordTable`

## RELATED LINKS

- None
