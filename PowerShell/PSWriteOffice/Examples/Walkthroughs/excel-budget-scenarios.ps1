$scenarios = @(
    [pscustomobject]@{ Scenario = 'Conservative'; Units = 800;  'Unit price' = 85; Revenue = 0; 'Fixed cost' = 42000; Contribution = 0 }
    [pscustomobject]@{ Scenario = 'Expected';     Units = 1100; 'Unit price' = 85; Revenue = 0; 'Fixed cost' = 42000; Contribution = 0 }
    [pscustomobject]@{ Scenario = 'Growth';       Units = 1500; 'Unit price' = 85; Revenue = 0; 'Fixed cost' = 42000; Contribution = 0 }
)

New-OfficeExcel -Path .\budget-scenarios.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Scenarios' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'Budget scenarios, next quarter' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Change units, price or fixed cost. Revenue and contribution follow.'

        ExcelTable $scenarios -Address A4 -Name Scenarios -TableStyle TableStyleMedium2 -NoAutoFilter -ColumnFormat @{
            Units = '#,##0'
            'Unit price' = '#,##0.00'
            Revenue = '#,##0'
            'Fixed cost' = '#,##0'
            Contribution = '#,##0'
        } -CalculatedColumn @{
            Revenue = '[@Units]*[@[Unit price]]'
            Contribution = '[@Revenue]-[@[Fixed cost]]'
        }
        ExcelChart -Table Scenarios -Type ColumnClustered -Address A10 -Title 'Contribution by scenario (EUR)' `
            -Category Scenario -Value 'Contribution' -Width 660px -Height 260px
        Set-OfficeExcelColumn A -Width 20
        foreach ($column in 'B', 'C', 'D', 'E', 'F') { Set-OfficeExcelColumn $column -Width 14 -Alignment Right }
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
