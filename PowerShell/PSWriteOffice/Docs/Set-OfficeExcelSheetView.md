---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Set-OfficeExcelSheetView
## SYNOPSIS
Sets frozen or split panes, gridlines, direction, zoom and view mode for a worksheet.

## SYNTAX
### Freeze (Default)
```powershell
Set-OfficeExcelSheetView [-Sheet <OfficeSheetSelector>] [-FreezeRows <Int32>] [-FreezeColumns <Int32>] [-NoGridlines] [-RightToLeft] [-Zoom <UInt32>] [-ZoomNormal <UInt32>] [-View <ExcelWorksheetViewKind>] [-PassThru] [-Document <ExcelDocument>] [<CommonParameters>]
```

### Split
```powershell
Set-OfficeExcelSheetView [-Sheet <OfficeSheetSelector>] [-SplitLeft <OfficeLength>] [-SplitTop <OfficeLength>] [-SplitTopLeftCell <string>] [-NoGridlines] [-RightToLeft] [-Zoom <UInt32>] [-ZoomNormal <UInt32>] [-View <ExcelWorksheetViewKind>] [-PassThru] [-Document <ExcelDocument>] [<CommonParameters>]
```

## DESCRIPTION
Omitted settings keep their values; explicitly false switches reverse their setting.
Set both frozen dimensions to zero to unfreeze the sheet, and both split sizes to zero to remove a split.

## EXAMPLES

### EXAMPLE 1
```powershell
ExcelSheet 'Dashboard' { Set-OfficeExcelSheetView -FreezeRows 3 -FreezeColumns 1 -NoGridlines -Zoom 85 }
```


### EXAMPLE 2
```powershell
Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
    ExcelSheet 'Orders' {
        Set-OfficeExcelSheetView -FreezeRows 1
    }
}
```

Keeps the first row visible while scrolling the Orders sheet.

### EXAMPLE 3
```powershell
New-OfficeExcel -Path .\Reports\Operations.xlsx {
    ExcelSheet 'Dashboard' {
        ExcelTable (Import-OfficeCsv -Path .\Data\Site-Kpis.csv) -Address A3
        Set-OfficeExcelSheetView -FreezeRows 3 -FreezeColumns 1 -NoGridlines -Zoom 85
    }
}
```

Hides gridlines, zooms out and freezes the title rows and the label column of the dashboard sheet.

### EXAMPLE 4
```powershell
Open-OfficeExcel -Path .\Reports\Inventory.xlsx {
    ExcelSheet 'Stock' {
        Set-OfficeExcelSheetView -SplitLeft 150pt -SplitTop 60pt -SplitTopLeftCell D5
    }
}
```

Adds split bars 150 points from the left and 60 points from the top edge of the window, so each pane scrolls on its own.

## PARAMETERS

### -Document
Gets or sets an explicit live document; omission uses the enclosing content block.

```yaml
Type: ExcelDocument
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -FreezeColumns
Gets or sets the number of frozen left columns; omission preserves the current column count.

```yaml
Type: Int32
Parameter Sets: Freeze
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -FreezeRows
Gets or sets the number of frozen top rows; omission preserves the current row count.

```yaml
Type: Int32
Parameter Sets: Freeze
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -NoGridlines
Gets or sets whether gridlines are hidden; explicitly false shows them.

```yaml
Type: SwitchParameter
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -PassThru
Gets or sets whether to emit the edited native worksheet.

```yaml
Type: SwitchParameter
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -RightToLeft
Gets or sets right-to-left layout; explicitly false restores left-to-right.

```yaml
Type: SwitchParameter
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Sheet
Gets or sets a worksheet name, one-based position or native worksheet.

```yaml
Type: OfficeSheetSelector
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SplitLeft
Gets or sets the width of the left pane of a split window, row headings included, for example 150pt; zero removes the vertical split bar.

```yaml
Type: OfficeLength
Parameter Sets: Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SplitTop
Gets or sets the height of the top pane of a split window, column headings included, for example 60pt; zero removes the horizontal split bar.

```yaml
Type: OfficeLength
Parameter Sets: Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -SplitTopLeftCell
Gets or sets the A1 address of the first visible cell in the bottom-right pane of a split window.

```yaml
Type: String
Parameter Sets: Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -View
Gets or sets the worksheet view mode.

```yaml
Type: ExcelWorksheetViewKind
Parameter Sets: Freeze, Split
Aliases: None
Possible values: Normal, PageBreakPreview, PageLayout

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -Zoom
Gets or sets the current zoom percentage from 10 to 400.

```yaml
Type: UInt32
Parameter Sets: Freeze, Split
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: False
Accept wildcard characters: False
```

### -ZoomNormal
Gets or sets the normal-view zoom percentage from 10 to 400.

```yaml
Type: UInt32
Parameter Sets: Freeze, Split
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

- `OfficeIMO.Excel.ExcelDocument`

## OUTPUTS

- `OfficeIMO.Excel.ExcelSheet`

## RELATED LINKS

- None
