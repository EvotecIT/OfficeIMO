---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeExcelChartErrorBar
## SYNOPSIS
Adds, replaces or removes series error bars.

## SYNTAX
### Index (Default)
```powershell
Set-OfficeExcelChartErrorBar [-Chart] <ExcelChart> -Index <int> [-ValueType <OfficeChartErrorBarValueType>] [-Value <double>] [-Type <OfficeChartErrorBarType>] [-Direction <OfficeChartErrorBarDirection>] [-PlusRange <string>] [-MinusRange <string>] [-NoEndCap] [-LineColor <OfficeColor>] [-LineWidth <OfficeLength>] [-Remove] [-PassThru] [<CommonParameters>]
```

### Name
```powershell
Set-OfficeExcelChartErrorBar [-Chart] <ExcelChart> -Name <string> [-CaseSensitive] [-ValueType <OfficeChartErrorBarValueType>] [-Value <double>] [-Type <OfficeChartErrorBarType>] [-Direction <OfficeChartErrorBarDirection>] [-PlusRange <string>] [-MinusRange <string>] [-NoEndCap] [-LineColor <OfficeColor>] [-LineWidth <OfficeLength>] [-Remove] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Adds, replaces or removes series error bars.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeExcel -Path .\Reports\Latency.xlsx {
    ExcelSheet 'Latency' {
        ExcelChart -InputObject (Import-OfficeCsv -Path .\Data\Latency.csv) -Category Day -Value Milliseconds -Type Column -Address A1 -PassThru | Set-OfficeExcelChartErrorBar -Index 1 -ValueType Percentage -Value 5
    }
}
```

Adds plus and minus error bars of 5 percent of each value to the first series.

### EXAMPLE 2
```powershell
New-OfficeExcel -Path .\Reports\Latency.xlsx {
    ExcelSheet 'Latency' {
        $chart = ExcelChart -InputObject (Import-OfficeCsv -Path .\Data\Latency.csv) -Category Day -Value Milliseconds -Type Line -Address E1 -PassThru
        Set-OfficeExcelChartErrorBar -Chart $chart -Name Milliseconds -ValueType Custom -PlusRange 'C2:C8' -MinusRange 'D2:D8' -LineColor '#7F7F7F'
    }
}
```

Draws error bars whose plus and minus lengths come from columns C and D.

### EXAMPLE 3
```powershell
$chart | Set-OfficeExcelChartErrorBar -Index 1 -Remove
```

Removes every error bar of the first series.

## PARAMETERS

### -CaseSensitive
Matches the series name using ordinal case sensitivity. Omission ignores case.

```yaml
Type: SwitchParameter
Parameter Sets: Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Chart
Chart to update.

```yaml
Type: ExcelChart
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Direction
Bar direction. X bars apply to scatter and bubble charts only.

```yaml
Type: OfficeChartErrorBarDirection
Parameter Sets: Index, Name
Aliases: None
Possible values: X, Y

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Index
One-based series index.

```yaml
Type: Int32
Parameter Sets: Index
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LineColor
Bar line color. Named colors and hexadecimal values are accepted.

```yaml
Type: OfficeColor
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -LineWidth
Physical line width; numbers are interpreted as points.

```yaml
Type: OfficeLength
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -MinusRange
Cell range holding the minus lengths of custom bars.

```yaml
Type: String
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Name
Series name.

```yaml
Type: String
Parameter Sets: Name
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoEndCap
Draws the bars without end caps.

```yaml
Type: SwitchParameter
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Emits the native result after the operation.

```yaml
Type: SwitchParameter
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PlusRange
Cell range holding the plus lengths of custom bars.

```yaml
Type: String
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Remove
Removes the series error bars instead of setting them; with Direction, only bars in that direction.

```yaml
Type: SwitchParameter
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Type
Which sides of each point the bars extend to.

```yaml
Type: OfficeChartErrorBarType
Parameter Sets: Index, Name
Aliases: None
Possible values: Both, Plus, Minus

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Value
Fixed amount, percentage or number of standard deviations. Ignored for standard error and custom bars.

```yaml
Type: Double
Parameter Sets: Index, Name
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ValueType
How the bar length is measured: a fixed value, a percentage of each point, standard deviations, the standard error or cell ranges.

```yaml
Type: OfficeChartErrorBarValueType
Parameter Sets: Index, Name
Aliases: None
Possible values: Fixed, Percentage, StandardDeviation, StandardError, Custom

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Excel.ExcelChart`

## OUTPUTS

- `OfficeIMO.Excel.ExcelChart`

## RELATED LINKS

- None
