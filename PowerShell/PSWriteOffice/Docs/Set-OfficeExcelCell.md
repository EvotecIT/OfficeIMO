---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeExcelCell
## SYNOPSIS
Sets a cell value, formula, rich text, number format, fill, indent or protection.

## SYNTAX
### Address (Default)
```powershell
Set-OfficeExcelCell [-Address] <string> [[-Value] <Object>] [-Formula <string>] [-Document <ExcelDocument>] [-Sheet <OfficeSheetSelector>] [-NumberFormat <string>] [-BackgroundColor <OfficeColor>] [-Pattern <ExcelPatternType>] [-PatternColor <OfficeColor>] [-Indent <Int32>] [-Unlocked] [-HideFormula] [-GradientFrom <OfficeColor>] [-GradientTo <OfficeColor>] [-GradientAngle <Double>] [-PassThru] [<CommonParameters>]
```

### Coordinates
```powershell
Set-OfficeExcelCell [[-Value] <Object>] -Row <Int32> -Column <Object> [-Formula <string>] [-Document <ExcelDocument>] [-Sheet <OfficeSheetSelector>] [-NumberFormat <string>] [-BackgroundColor <OfficeColor>] [-Pattern <ExcelPatternType>] [-PatternColor <OfficeColor>] [-Indent <Int32>] [-Unlocked] [-HideFormula] [-GradientFrom <OfficeColor>] [-GradientTo <OfficeColor>] [-GradientAngle <Double>] [-PassThru] [<CommonParameters>]
```

## DESCRIPTION
Sets a cell value, formula, rich text, number format or fill.

## EXAMPLES

### EXAMPLE 1
```powershell
New-OfficeExcel -Path .\Budget.xlsx {
    ExcelSheet 'Summary' {
        Set-OfficeExcelCell A1 'Budget 2027'
    }
}
```

Writes a heading into A1 of the Summary sheet.

### EXAMPLE 2
```powershell
New-OfficeExcel -Path .\Estimates\Migration-Cost.xlsx {
    ExcelSheet 'Estimate' {
        Set-OfficeExcelCell A1 'Servers'
        Set-OfficeExcelCell B1 42
        Set-OfficeExcelCell A2 'Cost per server'
        Set-OfficeExcelCell B2 1850 -NumberFormat '#,##0.00'
        Set-OfficeExcelCell A3 'Total'
        Set-OfficeExcelCell B3 -Formula '=B1*B2' -NumberFormat '#,##0.00' -BackgroundColor '#FEF3C7'
    }
}
```

Writes labels, inputs and formulas for a cost estimate, formatting the result as currency.

### EXAMPLE 3
```powershell
Open-OfficeExcel -Path .\Reports\Status.xlsx {
    ExcelSheet 'Summary' {
        Set-OfficeExcelCell B2 {
            ExcelText 'Status: ' -Bold
            ExcelText 'On track' -Bold -Color Success
        }
    }
}
```

Passes a block of text runs as the value, so one cell mixes bold and coloured text.

### EXAMPLE 4
```powershell
New-OfficeExcel -Path .\Estimates\Quote.xlsx {
    ExcelSheet 'Quote' {
        Set-OfficeExcelCell A1 'Quantity'
        Set-OfficeExcelCell B1 10 -Unlocked -BackgroundColor '#FFF2CC'
        Set-OfficeExcelCell A2 'Total'
        Set-OfficeExcelCell B2 -Formula '=B1*125' -HideFormula
        Protect-OfficeExcelSheet
    }
}
```

Users can change the quantity in B1, while B2 stays locked and its formula is hidden from the formula bar.

## PARAMETERS

### -Address
A1 address of the target cell.

```yaml
Type: String
Parameter Sets: Address
Aliases: None
Possible values:

Required: True
Position: 0
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -BackgroundColor
Cell fill colour expressed as a literal OfficeColor or theme role.

```yaml
Type: OfficeColor
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Column
1-based column index.

```yaml
Type: Object
Parameter Sets: Coordinates
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Document
Caller-owned workbook; omission uses the enclosing Excel content block.

```yaml
Type: ExcelDocument
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Formula
Formula text (without leading =).

```yaml
Type: String
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -GradientAngle
Linear fill angle in degrees.

```yaml
Type: Double
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -GradientFrom
First fill colour; GradientTo is required with it.

```yaml
Type: OfficeColor
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -GradientTo
Second fill colour; GradientFrom is required with it.

```yaml
Type: OfficeColor
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -HideFormula
Hides the cell formula while the sheet is protected; -HideFormula:$false shows it again.

```yaml
Type: SwitchParameter
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Indent
Indent level from 0 to 250; zero removes the indent.

```yaml
Type: Int32
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NumberFormat
Number format code to apply.

```yaml
Type: String
Parameter Sets: Address, Coordinates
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
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Pattern
Fill pattern drawn in PatternColor over BackgroundColor; Solid (the default) fills with BackgroundColor.

```yaml
Type: ExcelPatternType
Parameter Sets: Address, Coordinates
Aliases: None
Possible values: None, Solid, MediumGray, DarkGray, LightGray, DarkHorizontal, DarkVertical, DarkDown, DarkUp, DarkGrid, DarkTrellis, LightHorizontal, LightVertical, LightDown, LightUp, LightGrid, LightTrellis, Gray125, Gray0625

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PatternColor
Colour of the fill pattern; omission leaves Excel's automatic colour.

```yaml
Type: OfficeColor
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Row
1-based row index.

```yaml
Type: Int32
Parameter Sets: Coordinates
Aliases: None
Possible values:

Required: True
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Worksheet name, one-based position or native worksheet object. Multi-sheet commands also accept wildcard names.

```yaml
Type: OfficeSheetSelector
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Unlocked
Unlocks the cell so it stays editable when the sheet is protected; -Unlocked:$false locks it again.

```yaml
Type: SwitchParameter
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Value
Value or values consumed by the selected operation.

```yaml
Type: Object
Parameter Sets: Address, Coordinates
Aliases: None
Possible values:

Required: False
Position: 1
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### CommonParameters
This cmdlet supports the common parameters: -Debug, -ErrorAction, -ErrorVariable, -InformationAction, -InformationVariable, -OutVariable, -OutBuffer, -PipelineVariable, -Verbose, -WarningAction, and -WarningVariable. For more information, see [about_CommonParameters](http://go.microsoft.com/fwlink/?LinkID=113216).

## INPUTS

- `OfficeIMO.Excel.ExcelDocument`

## OUTPUTS

- `OfficeIMO.Excel.ExcelCell`

## RELATED LINKS

- None
