---
external help file: PSWriteOffice-help.xml
Module Name: PSWriteOffice
online version: https://github.com/EvotecIT/OfficeIMO
schema: 2.0.0
---
# Remove-OfficeExcelSheet
## SYNOPSIS
Removes a worksheet from a workbook.

## SYNTAX
### Default (Default)
```powershell
Remove-OfficeExcelSheet [-Sheet] <OfficeSheetSelector> [-Document <ExcelDocument>] [-WhatIf] [-Confirm] [<CommonParameters>]
```

## DESCRIPTION
Uses the explicit or enclosing live workbook. Save it explicitly to persist the change.

## EXAMPLES

### EXAMPLE 1
```powershell
Open-OfficeExcel -Path .\Reports\Q3-Sales.xlsx {
    Remove-OfficeExcelSheet -Sheet Scratch
}
```

Deletes the Scratch worksheet and saves the workbook when the block completes.

### EXAMPLE 2
```powershell
$book = Open-OfficeExcel -Path .\Reports\Tickets.xlsx
$book.Sheets | Where-Object Name -like '2025-*' | ForEach-Object { Remove-OfficeExcelSheet -Document $book -Sheet $_ }
Save-OfficeExcel -Document $book
Close-OfficeExcel -Document $book
```

Removes every sheet whose name starts with 2025- from a workbook kept open.

## PARAMETERS

### -Document
Gets or sets an explicit live document; omission uses the enclosing content block.

```yaml
Type: ExcelDocument
Parameter Sets: Default
Aliases: None
Possible values:

Required: False
Position: named
Default value: None
Accept pipeline input: True (ByValue)
Accept wildcard characters: False
```

### -Sheet
Worksheet name, one-based position or native worksheet to remove.

```yaml
Type: OfficeSheetSelector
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

- `OfficeIMO.Excel.ExcelDocument`

## OUTPUTS

- `System.Void`

## RELATED LINKS

- None
