$months = @(
    [pscustomobject]@{ Month = 'January';  Opening = 18000; Receipts = 24000; Payments = 21000; 'Net flow' = 0; Closing = 0 }
    [pscustomobject]@{ Month = 'February'; Opening = 0;     Receipts = 26000; Payments = 28000; 'Net flow' = 0; Closing = 0 }
    [pscustomobject]@{ Month = 'March';    Opening = 0;     Receipts = 22000; Payments = 25000; 'Net flow' = 0; Closing = 0 }
    [pscustomobject]@{ Month = 'April';    Opening = 0;     Receipts = 29000; Payments = 24000; 'Net flow' = 0; Closing = 0 }
    [pscustomobject]@{ Month = 'May';      Opening = 0;     Receipts = 27000; Payments = 26000; 'Net flow' = 0; Closing = 0 }
    [pscustomobject]@{ Month = 'June';     Opening = 0;     Receipts = 31000; Payments = 27000; 'Net flow' = 0; Closing = 0 }
)

New-OfficeExcel -Path .\cash-flow-forecast.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Cash flow' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Cash-flow forecast' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'January to June 2027, amounts in EUR. Closing cash rolls into the next month.'

        ExcelTable $months -Address A4 -Name CashFlow -TableStyle TableStyleMedium2 -NoAutoFilter -ColumnFormat @{
            Opening = '#,##0'
            Receipts = '#,##0'
            Payments = '#,##0'
            'Net flow' = '#,##0'
            Closing = '#,##0'
        } -CalculatedColumn @{
            'Net flow' = '[@Receipts]-[@Payments]'
            Closing = '[@Opening]+[@[Net flow]]'
        }
        # Each month opens with the closing balance above it.
        foreach ($row in 6..10) { Set-OfficeExcelCell "B$row" -Formula "F$($row - 1)" }
        ExcelValidation C5:D10 -Type WholeNumber -Operator Between -Value 0 -SecondValue 1000000
        ExcelChart -Table CashFlow -Type Line -Address A13 -Title 'Closing cash (EUR)' `
            -Category Month -Value 'Closing' -Width 640px -Height 260px
        Set-OfficeExcelColumn A -Width 16
        foreach ($column in 'B', 'C', 'D', 'E', 'F') { Set-OfficeExcelColumn $column -Width 14 -Alignment Right }
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
