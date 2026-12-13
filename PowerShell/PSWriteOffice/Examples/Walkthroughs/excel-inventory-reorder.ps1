$stock = @(
    [pscustomobject]@{ Item = 'USB-C dock';        'On hand' = 8;  Target = 20; 'Order qty' = 0; 'Unit cost' = 115; 'Order cost' = 0 }
    [pscustomobject]@{ Item = 'Wireless keyboard'; 'On hand' = 24; Target = 20; 'Order qty' = 0; 'Unit cost' = 42;  'Order cost' = 0 }
    [pscustomobject]@{ Item = 'Headset';           'On hand' = 5;  Target = 15; 'Order qty' = 0; 'Unit cost' = 64;  'Order cost' = 0 }
    [pscustomobject]@{ Item = 'Laptop stand';      'On hand' = 12; Target = 12; 'Order qty' = 0; 'Unit cost' = 28;  'Order cost' = 0 }
    [pscustomobject]@{ Item = 'Travel adapter';    'On hand' = 3;  Target = 10; 'Order qty' = 0; 'Unit cost' = 19;  'Order cost' = 0 }
)

New-OfficeExcel -Path .\inventory-reorder.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Reorder' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Inventory replenishment plan' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Stock count of 14 September 2026, costs in EUR. Order quantity is the gap to target.'

        ExcelTable $stock -Address A4 -Name Stock -TableStyle TableStyleMedium2 -ColumnFormat @{
            'Unit cost' = '#,##0.00'
            'Order cost' = '#,##0.00'
        } -CalculatedColumn @{
            'Order qty' = 'MAX([@Target]-[@[On hand]],0)'
            'Order cost' = '[@[Order qty]]*[@[Unit cost]]'
        }
        ExcelValidation B5:C9 -Type WholeNumber -Operator Between -Value 0 -SecondValue 10000
        ExcelConditionalFormat -Range D5:D9 -Rule CellIs -Operator GreaterThan -Value 0 -BackgroundColor '#FEF3C7'
        Set-OfficeExcelCell A11 'Order total'
        Set-OfficeExcelCell F11 -Formula 'SUM(Stock[Order cost])' -NumberFormat '#,##0.00'
        Set-OfficeExcelRow 11 -Bold
        Set-OfficeExcelColumn A -Width 22
        Set-OfficeExcelColumn B -Width 12 -Alignment Right
        Set-OfficeExcelColumn C -Width 12 -Alignment Right
        Set-OfficeExcelColumn D -Width 12 -Alignment Right
        Set-OfficeExcelColumn E -Width 12 -Alignment Right
        Set-OfficeExcelColumn F -Width 14 -Alignment Right
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
