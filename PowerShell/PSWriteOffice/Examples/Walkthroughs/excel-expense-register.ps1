$expenses = @(
    [pscustomobject]@{ Date = [datetime]'2026-09-02'; Description = 'Client workshop travel'; Category = 'Travel';    Amount = 184.5; Status = 'Approved' }
    [pscustomobject]@{ Date = [datetime]'2026-09-04'; Description = 'Training materials';     Category = 'Training';  Amount = 62.0;  Status = 'Approved' }
    [pscustomobject]@{ Date = [datetime]'2026-09-07'; Description = 'Project meeting';        Category = 'Meals';     Amount = 48.75; Status = 'Submitted' }
    [pscustomobject]@{ Date = [datetime]'2026-09-09'; Description = 'Replacement headset';    Category = 'Equipment'; Amount = 89.9;  Status = 'Submitted' }
    [pscustomobject]@{ Date = [datetime]'2026-09-14'; Description = 'Hotel, Hamburg visit';   Category = 'Travel';    Amount = 236.0; Status = 'Submitted' }
)

New-OfficeExcel -Path .\expense-register.xlsx -Theme Modern -SaveOptions @{ EvaluateFormulas = $true } {
    ExcelSheet 'Expenses' {
        Set-OfficeExcelSheetView -NoGridlines
        Set-OfficeExcelCell A1 (ExcelText 'September expense register' -Bold -Size 20)
        Set-OfficeExcelRow 1 -Height 34
        Set-OfficeExcelCell A2 'Pick a category and status from the list in each cell. The total follows the table.'

        ExcelTable $expenses -Address A4 -Name Expenses -TableStyle TableStyleMedium2 -ColumnFormat @{
            Date = 'd mmm yyyy'
            Amount = '#,##0.00'
        }
        ExcelValidation -Type List -Table Expenses -Header Category -Values Travel, Training, Meals, Equipment
        ExcelValidation -Type List -Table Expenses -Header Status -Values Submitted, Approved, Returned
        Set-OfficeExcelCell C11 'Total (EUR)'
        Set-OfficeExcelCell D11 -Formula 'SUM(Expenses[Amount])' -NumberFormat '#,##0.00'
        Set-OfficeExcelRow 11 -Bold
        Set-OfficeExcelColumn A -Width 14
        Set-OfficeExcelColumn B -Width 30
        Set-OfficeExcelColumn C -Width 16
        Set-OfficeExcelColumn D -Width 14 -Alignment Right
        Set-OfficeExcelColumn E -Width 16
        Set-OfficeExcelPageSetup -FitToWidth 1 -FitToHeight 0
    }
}
